from __future__ import annotations

import os
import queue
import re
import subprocess
import sys
import threading
import unicodedata
from pathlib import Path
from tkinter import filedialog

import pandas as pd

from honorarios_app.config.constants import APP_TITLE
from honorarios_app.core.processor import Processor
from honorarios_app.services.specialty_factory import (
    build_specialty_help_message,
    validate_input_file_for_specialty,
)


class AppController:
    def __init__(self, view) -> None:
        self.view = view
        self.processor = Processor()
        self.ultimo_archivo_generado: str = ""
        self.ultimo_resultado = None
        self.historial_procesos: list[dict] = []
        self._cola: queue.Queue = queue.Queue()
        self._proceso_activo = False

    # =============================
    # UTILIDADES DE RUTAS
    # =============================
    def _get_app_base_path(self) -> Path:
        """
        Devuelve la ruta base correcta para recursos en:
        - desarrollo
        - PyInstaller onefile (sys._MEIPASS)
        - PyInstaller onedir (_internal o carpeta del exe)
        """
        if getattr(sys, "frozen", False):
            if hasattr(sys, "_MEIPASS"):
                return Path(sys._MEIPASS)

            exe_dir = Path(sys.executable).resolve().parent
            internal_dir = exe_dir / "_internal"
            if internal_dir.exists():
                return internal_dir
            return exe_dir

        return Path(__file__).resolve().parents[2]

    def _get_resource_path(self, *parts: str) -> Path:
        return self._get_app_base_path() / "honorarios_app" / "resources" / Path(*parts)

    # =============================
    # UTILIDADES DE NOMBRE DE SALIDA
    # =============================
    def _sanitize_filename_part(self, text: str) -> str:
        normalized = unicodedata.normalize("NFKD", text or "")
        ascii_text = normalized.encode("ASCII", "ignore").decode("ASCII")
        ascii_text = re.sub(r"[^\w\-. ]", "", ascii_text)
        ascii_text = re.sub(r"\s+", "_", ascii_text.strip())
        return ascii_text.upper()

    def _build_suggested_output_name(self) -> str:
        especialidad = self.view.get_especialidad()
        archivo = self.view.get_archivo()

        if not especialidad or not archivo:
            return ""

        input_name = Path(archivo).stem
        parts = ["HONORARIOS", self._sanitize_filename_part(especialidad)]

        parts.append(self._sanitize_filename_part(input_name))
        return "_".join([p for p in parts if p]) + ".xlsx"

    def actualizar_nombre_salida_automatico(self) -> None:
        suggested = self._build_suggested_output_name()
        if suggested:
            self.view.set_output_filename(suggested)

    # =============================
    # EVENTOS UI
    # =============================
    def on_specialty_changed(self) -> None:
        especialidad = self.view.get_especialidad()
        self.view.set_especialidad_metric(especialidad or "—")
        self.view.log(f"Especialidad seleccionada: {especialidad}", "info")
        self.view.set_estado("Especialidad seleccionada")

        self.actualizar_nombre_salida_automatico()

    def seleccionar_archivo(self) -> None:
        ruta = filedialog.askopenfilename(
            title="Seleccionar archivo Excel",
            filetypes=[
                ("Archivos Excel", "*.xlsx *.xls"),
                ("Todos los archivos", "*.*"),
            ],
        )

        if not ruta:
            return

        self.view.set_archivo(ruta)
        self.view.log(f"Archivo seleccionado: {ruta}", "ok")
        self.view.set_estado("Archivo cargado")
        self.view.set_progreso(5, "Archivo seleccionado")
        self.actualizar_nombre_salida_automatico()

    def seleccionar_carpeta_salida(self) -> None:
        ruta = filedialog.askdirectory(title="Seleccionar carpeta de salida")

        if not ruta:
            return

        self.view.set_carpeta_salida(ruta)
        self.view.log(f"Carpeta de salida seleccionada: {ruta}", "ok")
        self.view.set_estado("Carpeta de salida configurada")

    # =============================
    # VALIDACIONES
    # =============================
    def validar_archivo(self) -> None:
        especialidad = self.view.get_especialidad()
        archivo = self.view.get_archivo()

        if not especialidad:
            self.view.mostrar_error("Debes seleccionar una especialidad.")
            return

        if not archivo:
            self.view.mostrar_error("Debes seleccionar un archivo Excel.")
            return

        if not Path(archivo).exists():
            self.view.mostrar_error("El archivo seleccionado no existe.")
            return

        self.view.log("Iniciando validación del archivo según especialidad...", "info")
        self.view.set_estado("Validando archivo")
        self.view.set_progreso(10, "Leyendo hojas del archivo")

        try:
            result = validate_input_file_for_specialty(especialidad, archivo)
        except Exception as exc:
            self.view.set_estado("Error en validación")
            self.view.log(f"Error validando archivo: {exc}", "error")
            self.view.mostrar_error(
                "No fue posible validar el archivo.\n\n"
                f"Detalle: {exc}"
            )
            return

        self.view.set_progreso(100, "Validación completada")

        detected = result.get("detected_sheets", [])
        missing = result.get("missing_required", [])

        self.view.log(
            f"Hojas detectadas en el archivo: {', '.join(detected) if detected else 'Ninguna'}",
            "info",
        )

        if result.get("success"):
            self.view.set_estado("Archivo validado")
            self.view.log("El archivo cumple con las hojas obligatorias.", "ok")

            optional_results = result.get("optional_results", [])
            for item in optional_results:
                if item.get("matched"):
                    self.view.log(
                        f"Hoja opcional encontrada: {item.get('label')}",
                        "ok",
                    )

            mensaje = (
                f"La validación para '{especialidad}' fue exitosa.\n\n"
                "El archivo contiene las hojas obligatorias requeridas."
            )
            self.view.mostrar_info("Validación exitosa", mensaje)
            return

        self.view.set_estado("Archivo inválido")
        self.view.log(
            f"Faltan hojas obligatorias: {', '.join(missing)}",
            "warn",
        )

        mensaje = (
            f"El archivo NO cumple con las hojas obligatorias para '{especialidad}'.\n\n"
            "Faltan:\n"
            + "\n".join(f"• {item}" for item in missing)
        )
        self.view.mostrar_error(mensaje)

    def validar_especialidad(self) -> None:
        especialidad = self.view.get_especialidad()

        if not especialidad:
            self.view.mostrar_error("Debes seleccionar una especialidad.")
            return

        mensaje = build_specialty_help_message(especialidad)
        self.view.log(
            f"Se consultaron las hojas obligatorias para la especialidad {especialidad}.",
            "info",
        )
        self.view.mostrar_info("Requisitos de la especialidad", mensaje)

    # =============================
    # PROCESAMIENTO
    # =============================
    def procesar(self) -> None:
        especialidad = self.view.get_especialidad()
        archivo = self.view.get_archivo()
        carpeta_salida = self.view.get_carpeta_salida()
        output_filename = self.view.get_output_filename()

        if not especialidad:
            self.view.mostrar_error("Debes seleccionar una especialidad.")
            return

        if not archivo:
            self.view.mostrar_error("Debes seleccionar un archivo Excel.")
            return

        if not Path(archivo).exists():
            self.view.mostrar_error("El archivo seleccionado no existe.")
            return

        if not carpeta_salida:
            self.view.mostrar_error("Debes seleccionar una carpeta de salida.")
            return

        if not Path(carpeta_salida).exists():
            self.view.mostrar_error("La carpeta de salida no existe.")
            return

        if not output_filename:
            self.view.mostrar_error("Debes indicar el nombre del archivo de salida.")
            return

        self.view.log("Iniciando procesamiento...", "info")
        self.view.set_estado("Procesando")
        self.view.set_progreso(20, "Preparando procesamiento")

        self.view.log(f"Especialidad: {especialidad}", "info")
        self.view.log(f"Archivo de entrada: {archivo}", "info")
        self.view.log(f"Carpeta de salida: {carpeta_salida}", "info")
        self.view.log(f"Archivo de salida sugerido/manual: {output_filename}", "info")

        if self._proceso_activo:
            return

        # El proceso corre en un hilo aparte para que la ventana no se congele.
        # El hilo solo deja mensajes en la cola; únicamente el hilo principal toca la ventana.
        self._proceso_activo = True
        self._cola = queue.Queue()
        self.view.set_procesando(True)
        cola = self._cola

        def trabajo() -> None:
            try:
                resultado = self.processor.run(
                    specialty_name=especialidad,
                    doctor_name="",
                    input_file=archivo,
                    output_dir=carpeta_salida,
                    output_filename=output_filename,
                    progress_callback=lambda valor, texto: cola.put(("progreso", valor, texto)),
                )
                cola.put(("fin", resultado))
            except BaseException as exc:  # noqa: BLE001 - nada debe dejar la ventana bloqueada
                cola.put(("excepcion", exc))

        threading.Thread(target=trabajo, name="liquidacion", daemon=True).start()
        self.view.programar(100, self._revisar_cola)

    def _revisar_cola(self) -> None:
        """Se ejecuta en el hilo principal: pinta el avance y detecta cuándo terminó el proceso."""
        try:
            while True:
                evento = self._cola.get_nowait()
                if evento[0] == "progreso":
                    self.view.set_progreso(evento[1], evento[2])
                elif evento[0] == "fin":
                    self._terminar_proceso(evento[1])
                    return
                else:
                    self._terminar_proceso_con_excepcion(evento[1])
                    return
        except queue.Empty:
            pass
        self.view.programar(100, self._revisar_cola)

    def _terminar_proceso_con_excepcion(self, exc: BaseException) -> None:
        self._proceso_activo = False
        self.view.set_procesando(False)
        self.view.set_estado("Error")
        self.view.log(f"Error inesperado: {exc}", "error")
        self.view.mostrar_error_detallado(
            paso="Procesamiento",
            causa="Ocurrió un error inesperado.",
            detalle=f"{type(exc).__name__}: {exc}",
            log_file="",
        )

    def _terminar_proceso(self, result) -> None:
        self._proceso_activo = False
        self.view.set_procesando(False)

        if not result.success:
            self.view.set_estado("Error")
            self.view.log(f"Error en el procesamiento:\n{result.error}", "error")
            if result.log_file:
                self.view.log(f"Registro de esta ejecución: {result.log_file}", "info")
            self.view.mostrar_error_detallado(
                paso=result.paso,
                causa=result.causa or result.error,
                detalle=result.detalle,
                log_file=result.log_file,
            )
            return

        self.ultimo_archivo_generado = result.output_file
        self.ultimo_resultado = result

        self.view.set_especialidad_metric(result.specialty)
        self.view.set_registros_metric(result.registros)
        self.view.set_no_fact_metric(result.no_facturables)
        self.view.set_estado("Finalizado")

        self.view.log("Procesamiento finalizado correctamente.", "ok")
        if result.hojas_generadas:
            self.view.log(
                f"Hojas generadas: {', '.join(result.hojas_generadas)}",
                "ok",
            )
        self.view.log(f"Archivo de salida: {result.output_file}", "ok")
        for aviso in result.avisos:
            self.view.log(aviso, "warn")

        self._guardar_historial(
            specialty=result.specialty,
            doctor=result.doctor,
            input_file=result.input_file,
            output_file=result.output_file,
            registros=result.registros,
            no_facturables=result.no_facturables,
            success=result.success,
        )

        mensaje = "El procesamiento ha finalizado correctamente."
        if result.avisos:
            mensaje += "\n\nAtención:\n" + "\n".join(result.avisos)
        self.view.mostrar_info("Proceso completado", mensaje)

    def simular_procesamiento(self) -> None:
        especialidad = self.view.get_especialidad()
        archivo = self.view.get_archivo()

        if not especialidad:
            self.view.mostrar_error("Debes seleccionar una especialidad.")
            return

        if not archivo:
            self.view.mostrar_error("Debes seleccionar un archivo Excel.")
            return

        if not Path(archivo).exists():
            self.view.mostrar_error("El archivo seleccionado no existe.")
            return

        self.view.log("Iniciando simulación del proceso...", "info")
        self.view.set_estado("Simulando")
        self.view.set_progreso(15, "Analizando archivo sin generar salida")

        try:
            result = validate_input_file_for_specialty(especialidad, archivo)
        except Exception as exc:
            self.view.set_estado("Error en simulación")
            self.view.log(f"Error simulando procesamiento: {exc}", "error")
            self.view.mostrar_error(
                "No fue posible simular el procesamiento.\n\n"
                f"Detalle: {exc}"
            )
            return

        detected = result.get("detected_sheets", [])
        missing = result.get("missing_required", [])
        success = result.get("success", False)

        self.view.set_progreso(100, "Simulación completada")
        self.view.set_estado("Simulación completada")

        mensaje = [
            f"Especialidad: {especialidad}",
            f"Archivo: {archivo}",
            "",
            f"Hojas detectadas: {', '.join(detected) if detected else 'Ninguna'}",
        ]

        if success:
            mensaje.append("Resultado de simulación: El archivo cumple para ser procesado.")
        else:
            mensaje.append("Resultado de simulación: El archivo no está listo para procesarse.")
            if missing:
                mensaje.append("")
                mensaje.append("Hojas faltantes:")
                mensaje.extend([f"• {item}" for item in missing])

        self.view.log("Simulación completada. No se generó archivo de salida.", "ok")
        self.view.mostrar_info("Simulación del procesamiento", "\n".join(mensaje))

    # =============================
    # FUNCIONES DE APOYO
    # =============================
    def diagnosticar_archivo(self) -> None:
        especialidad = self.view.get_especialidad()
        archivo = self.view.get_archivo()

        if not especialidad:
            self.view.mostrar_error("Debes seleccionar una especialidad.")
            return

        if not archivo:
            self.view.mostrar_error("Debes seleccionar un archivo Excel.")
            return

        try:
            result = validate_input_file_for_specialty(especialidad, archivo)
        except Exception as exc:
            self.view.log(f"Error en diagnóstico del archivo: {exc}", "error")
            self.view.mostrar_error(
                "No fue posible ejecutar el diagnóstico del archivo.\n\n"
                f"Detalle: {exc}"
            )
            return

        detected = result.get("detected_sheets", [])
        missing = result.get("missing_required", [])
        optional_results = result.get("optional_results", [])

        mensaje = [
            f"Diagnóstico del archivo para: {especialidad}",
            "",
            f"Hojas detectadas ({len(detected)}):",
        ]

        if detected:
            mensaje.extend([f"• {item}" for item in detected])
        else:
            mensaje.append("• Ninguna")

        mensaje.append("")

        if missing:
            mensaje.append("Hojas obligatorias faltantes:")
            mensaje.extend([f"• {item}" for item in missing])
            mensaje.append("")
        else:
            mensaje.append("No se detectaron hojas obligatorias faltantes.")
            mensaje.append("")

        if optional_results:
            mensaje.append("Resultados de hojas opcionales:")
            for item in optional_results:
                estado = "Encontrada" if item.get("matched") else "No encontrada"
                mensaje.append(f"• {item.get('label')}: {estado}")

        self.view.log("Diagnóstico del archivo completado.", "ok")
        self.view.mostrar_info("Diagnóstico del archivo", "\n".join(mensaje))

    def ver_inconsistencias(self) -> None:
        if not self.ultimo_resultado:
            self.view.mostrar_info(
                "Inconsistencias detectadas",
                "Aún no se ha ejecutado un procesamiento para analizar inconsistencias.",
            )
            return

        mensaje = [
            "Resumen general de inconsistencias detectadas:",
            "",
            f"Especialidad: {self.ultimo_resultado.specialty}",
            f"Médico / Grupo: {self.ultimo_resultado.doctor if self.ultimo_resultado.doctor else 'No aplica'}",
            f"No facturables: {self.ultimo_resultado.no_facturables}",
            "",
            "Revisa también:",
            "• La bitácora del sistema",
            "• Las hojas DUPLICADOS, ANULADOS, PENDIENTES X FACT o equivalentes en el archivo generado",
        ]

        self.view.log("Se consultó el panel de inconsistencias detectadas.", "info")
        self.view.mostrar_info("Inconsistencias detectadas", "\n".join(mensaje))

    def ver_historial(self) -> None:
        if not self.historial_procesos:
            self.view.mostrar_info(
                "Historial de ejecuciones",
                "Aún no hay procesos registrados en el historial.",
            )
            return

        lineas = ["Historial de ejecuciones recientes:", ""]
        for idx, item in enumerate(reversed(self.historial_procesos[-10:]), start=1):
            lineas.extend(
                [
                    f"{idx}. Fecha: {item['timestamp']}",
                    f"   Especialidad: {item['specialty']}",
                    f"   Médico / Grupo: {item['doctor'] or 'No aplica'}",
                    f"   Registros: {item['registros']}",
                    f"   No facturables: {item['no_facturables']}",
                    f"   Estado: {'Correcto' if item['success'] else 'Error'}",
                    f"   Salida: {item['output_file'] or 'No disponible'}",
                    "",
                ]
            )

        self.view.log("Se consultó el historial de ejecuciones.", "info")
        self.view.mostrar_info("Historial de ejecuciones", "\n".join(lineas))

    def abrir_configuracion(self) -> None:
        mensaje = (
            "Configuración del sistema\n\n"
            "Esta sección está preparada para futuras mejoras.\n\n"
            "Aquí podrás configurar, por ejemplo:\n"
            "• rutas por defecto\n"
            "• nombres automáticos de salida\n"
            "• comportamiento de exportación\n"
            "• opciones avanzadas de validación"
        )
        self.view.log("Se abrió la vista informativa de configuración.", "info")
        self.view.mostrar_info("Configuración del sistema", mensaje)

    # =============================
    # UTILIDADES
    # =============================
    def limpiar(self) -> None:
        if not self.view.confirmar("Confirmar", "¿Deseas limpiar el formulario?"):
            return

        self.view.combo_especialidad.set("")
        self.view.set_archivo("")
        self.view.set_carpeta_salida("")
        self.view.set_output_filename("")
        self.view.set_especialidad_metric("—")
        self.view.set_registros_metric(0)
        self.view.set_no_fact_metric(0)
        self.view.set_estado("En espera")
        self.view.set_progreso(0, "En espera")
        self.view.clear_log()
        self.view.log("Formulario reiniciado.", "ok")

        self.ultimo_archivo_generado = ""
        self.ultimo_resultado = None

    def abrir_carpeta_salida(self) -> None:
        if self.ultimo_archivo_generado:
            ruta = Path(self.ultimo_archivo_generado)
            if ruta.exists():
                self._abrir_ruta_seleccionando_archivo(str(ruta))
                return

        carpeta = self.view.get_carpeta_salida()

        if not carpeta:
            self.view.mostrar_error("No hay carpeta de salida seleccionada.")
            return

        if not Path(carpeta).exists():
            self.view.mostrar_error("La carpeta seleccionada no existe.")
            return

        self._abrir_ruta(carpeta)

    def abrir_ultimo_archivo(self) -> None:
        if not self.ultimo_archivo_generado:
            self.view.mostrar_error("Aún no hay archivo generado.")
            return

        ruta = Path(self.ultimo_archivo_generado)

        if ruta.exists():
            self._abrir_ruta(str(ruta))
            return

        if ruta.parent.exists():
            self._abrir_ruta(str(ruta.parent))
            return

        self.view.mostrar_error("No se encontró el último archivo generado.")

    def mostrar_ayuda(self) -> None:
        mensaje = (
            "Guía rápida de uso del módulo:\n\n"
            "1. Selecciona la especialidad.\n"
            "2. Si la especialidad lo requiere, selecciona el médico o grupo.\n"
            "3. Carga el archivo Excel de entrada.\n"
            "4. Selecciona la carpeta de salida.\n"
            "5. Revisa o modifica el nombre sugerido del archivo final.\n"
            "6. Usa 'Validar reglas de la especialidad' para conocer las hojas obligatorias.\n"
            "7. Usa 'Validar estructura del archivo' para comprobar si el Excel cumple.\n"
            "8. Haz clic en 'Procesar archivo y generar liquidación'.\n"
            "9. Revisa la bitácora del sistema.\n"
            "10. Usa 'Abrir carpeta de resultados' para localizar el archivo generado."
        )
        self.view.mostrar_info("Ayuda rápida", mensaje)

    def mostrar_manual(self) -> None:
        posibles_nombres = [
            "manual_usuario_modulo2.pdf",
            "manual_usuario.pdf",
            "manual.pdf",
        ]

        ruta_manual = None
        for nombre in posibles_nombres:
            candidata = self._get_resource_path(nombre)
            if candidata.exists():
                ruta_manual = candidata
                break

        if ruta_manual is None:
            self.view.mostrar_error(
                "No se encontró el manual PDF en la carpeta resources.\n\n"
                "Verifica que el archivo exista dentro de:\n"
                "honorarios_app/resources/"
            )
            return

        try:
            self._abrir_ruta(str(ruta_manual))
            self.view.log(f"Manual abierto correctamente: {ruta_manual}", "ok")
        except Exception as exc:
            self.view.log(f"No fue posible abrir el manual: {exc}", "error")
            self.view.mostrar_error(
                "No fue posible abrir el manual de usuario.\n\n"
                f"Detalle: {exc}"
            )

    def mostrar_acerca_de(self) -> None:
        mensaje = (
            f"{APP_TITLE}\n\n"
            "Aplicación para la liquidación de honorarios médicos por lo visto.\n"
            "Clínica San José de Cúcuta S.A.\n\n"
            "Estado actual:\n"
            "• Backend integrado por especialidad\n"
            "• Interfaz gráfica operativa\n"
            "• Lista para fase de documentación, manual e iconografía"
        )
        self.view.mostrar_info("Acerca del sistema", mensaje)

    # =============================
    # SOPORTE INTERNO
    # =============================
    def _guardar_historial(
        self,
        specialty: str,
        doctor: str,
        input_file: str,
        output_file: str,
        registros: int,
        no_facturables: int,
        success: bool,
    ) -> None:
        self.historial_procesos.append(
            {
                "timestamp": pd.Timestamp.now().strftime("%Y-%m-%d %H:%M:%S"),
                "specialty": specialty,
                "doctor": doctor,
                "input_file": input_file,
                "output_file": output_file,
                "registros": registros,
                "no_facturables": no_facturables,
                "success": success,
            }
        )

    def _abrir_ruta(self, ruta: str) -> None:
        try:
            if os.name == "nt":
                os.startfile(ruta)
            else:
                subprocess.Popen(["xdg-open", ruta])
        except Exception as exc:
            self.view.mostrar_error(
                f"No fue posible abrir la ruta.\n\nDetalle: {exc}"
            )

    def _abrir_ruta_seleccionando_archivo(self, ruta_archivo: str) -> None:
        try:
            if os.name == "nt":
                subprocess.run(
                    ["explorer", "/select,", str(Path(ruta_archivo))],
                    check=False,
                )
            else:
                self._abrir_ruta(str(Path(ruta_archivo).parent))
        except Exception as exc:
            self.view.mostrar_error(
                f"No fue posible abrir y seleccionar el archivo.\n\nDetalle: {exc}"
            )