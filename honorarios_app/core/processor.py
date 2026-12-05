from __future__ import annotations

import traceback
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Callable

from honorarios_app.config.specialty_requirements import (
    specialty_requires_doctor,
    validate_workbook_for_specialty,
)
from honorarios_app.core.errores import traducir_error
from honorarios_app.core.pasos import SeguimientoPasos
from honorarios_app.core.registro import RegistroEjecucion
from honorarios_app.specialties.registro import buscar_especialidad

ProgressCallback = Callable[[int, str], None]


@dataclass
class ProcessResult:
    success: bool
    specialty: str
    doctor: str = ""
    input_file: str = ""
    output_file: str = ""
    registros: int = 0
    no_facturables: int = 0
    hojas_generadas: list[str] = field(default_factory=list)
    summary: str = ""
    error: str = ""
    paso: str = ""
    causa: str = ""
    detalle: str = ""
    log_file: str = ""
    avisos: list[str] = field(default_factory=list)
    codigos_sin_tarifa: list[str] = field(default_factory=list)
    mes_tarifa: str = ""  # "MM/AAAA" del mes con el que se buscaron las tarifas
    pendientes: int | None = None


class Processor:
    def __init__(self) -> None:
        pass

    def run(
        self,
        specialty_name: str,
        input_file: str,
        output_dir: str,
        output_filename: str,
        doctor_name: str = "",
        progress_callback: ProgressCallback | None = None,
    ) -> ProcessResult:
        registro = RegistroEjecucion(specialty_name)
        registro.info(f"Inicio de liquidación: especialidad={specialty_name}")
        paso = "Validar parámetros de entrada"
        seguimiento: SeguimientoPasos | None = None

        try:
            self._report(progress_callback, 5, "Validando parámetros de entrada")
            self._validate_inputs(
                specialty_name=specialty_name,
                input_file=input_file,
                output_dir=output_dir,
                output_filename=output_filename,
                doctor_name=doctor_name,
            )

            input_path = Path(input_file)
            output_path = Path(output_dir)

            paso = "Validar la estructura del archivo Excel"
            self._report(progress_callback, 15, "Validando estructura del archivo")
            validation_result = self._validate_input_workbook(
                specialty_name=specialty_name,
                input_file=input_path,
            )

            paso = "Preparar la especialidad"
            self._report(progress_callback, 30, "Resolviendo procesador de especialidad")
            processor_class = self._resolve_specialty_processor(
                specialty_name=specialty_name,
                doctor_name=doctor_name,
            )

            self._report(progress_callback, 45, "Ejecutando procesamiento real")
            generated_file = self._resolve_output_file(
                output_dir=output_path,
                output_filename=output_filename,
            )

            def _avance(porcentaje: int, etiqueta: str) -> None:
                registro.info(f"Paso: {etiqueta}")
                self._report(progress_callback, porcentaje, etiqueta)

            def _mensaje_especialidad(*args) -> None:
                if args:
                    registro.info(str(args[-1]))
                actual = seguimiento.porcentaje if seguimiento else 45
                self._forward_specialty_log(progress_callback, actual, *args)

            processor_instance = processor_class(
                input_path=str(input_path),
                output_path=str(generated_file),
                progress_cb=_mensaje_especialidad,
            )
            seguimiento = SeguimientoPasos(processor_instance, al_cambiar=_avance)

            paso = "Procesamiento de la especialidad"
            processor_instance.process()

            paso = "Recolectar métricas del procesamiento"
            self._report(progress_callback, 85, "Recolectando métricas del procesamiento")
            specialty_result = self._collect_real_metrics(
                specialty_name=specialty_name,
                doctor_name=doctor_name,
                processor_instance=processor_instance,
                output_file=str(generated_file),
            )

            paso = "Construir el resumen final"
            self._report(progress_callback, 95, "Construyendo resumen final")
            result = self._build_result(
                specialty_name=specialty_name,
                doctor_name=doctor_name,
                input_file=str(input_path),
                output_file=str(generated_file),
                specialty_result=specialty_result,
                validation_result=validation_result,
            )
            result.log_file = str(registro.ruta) if registro.ruta else ""

            sin_tarifa = sorted(getattr(processor_instance, "codigos_sin_tarifa", None) or [])
            result.codigos_sin_tarifa = list(sin_tarifa)
            result.mes_tarifa = self._mes_de_tarifa(processor_instance)
            # "Pendientes x fact": el número de la hoja PENDIENTES X FACT (cada especialidad lo entrega a su manera)
            for clave in ("pendientes_total", "pendientes_count"):
                if clave in specialty_result:
                    result.pendientes = int(specialty_result[clave])
                    break
            if sin_tarifa:
                aviso = (
                    f"{len(sin_tarifa)} código(s) sin tarifa en la base: {', '.join(sin_tarifa)}. "
                    "Quedaron sin valor; pida a contratación la tarifa y cárguela antes de volver a liquidar."
                )
                result.avisos.append(aviso)
                result.summary += f"\nAviso: {aviso}"
                registro.info(f"AVISO: {aviso}")

            registro.info("Proceso finalizado correctamente")
            self._report(progress_callback, 100, "Proceso finalizado")
            return result

        except Exception as exc:
            if (
                seguimiento is not None
                and seguimiento.paso_actual
                and paso == "Procesamiento de la especialidad"
            ):
                paso = seguimiento.paso_actual
            traducido = traducir_error(exc, paso)
            registro.error(f"Falló el paso '{traducido.paso}': {traducido.detalle}")
            registro.error("Traza:\n" + traceback.format_exc())
            return ProcessResult(
                success=False,
                specialty=specialty_name,
                doctor=doctor_name,
                input_file=input_file,
                output_file="",
                registros=0,
                no_facturables=0,
                hojas_generadas=[],
                summary="",
                error=traducido.mensaje_usuario(),
                paso=traducido.paso,
                causa=traducido.causa,
                detalle=traducido.detalle,
                log_file=str(registro.ruta) if registro.ruta else "",
            )
        finally:
            registro.cerrar()

    @staticmethod
    def _mes_de_tarifa(processor_instance) -> str:
        """'MM/AAAA' del mes con el que la especialidad buscó las tarifas ('' si no se conoce)."""
        try:
            fecha = processor_instance._fecha_tarifa()
            return f"{fecha.month:02d}/{fecha.year}"
        except Exception:  # noqa: BLE001 - es solo informativo para el panel
            return ""

    # =============================
    # VALIDACIONES
    # =============================
    def _validate_inputs(
        self,
        specialty_name: str,
        input_file: str,
        output_dir: str,
        output_filename: str,
        doctor_name: str = "",
    ) -> None:
        if not specialty_name.strip():
            raise ValueError("No se recibió la especialidad a procesar.")

        if specialty_requires_doctor(specialty_name) and not doctor_name.strip():
            raise ValueError("La especialidad seleccionada requiere elegir un médico.")

        input_path = Path(input_file)
        if not input_path.exists():
            raise FileNotFoundError("El archivo de entrada no existe.")

        if input_path.suffix.lower() not in {".xlsx", ".xls"}:
            raise ValueError("El archivo de entrada debe ser un Excel válido.")

        output_path = Path(output_dir)
        if not output_path.exists():
            raise FileNotFoundError("La carpeta de salida no existe.")

        if not output_path.is_dir():
            raise ValueError("La ruta de salida no corresponde a una carpeta válida.")

        if not output_filename.strip():
            raise ValueError("No se indicó el nombre del archivo de salida.")

    def _validate_input_workbook(
        self,
        specialty_name: str,
        input_file: Path,
    ) -> dict[str, Any]:
        validation_result = validate_workbook_for_specialty(
            specialty_name=specialty_name,
            file_path=input_file,
        )

        if not validation_result.get("success", False):
            missing = validation_result.get("missing_required", [])
            missing_text = ", ".join(missing) if missing else "Hojas obligatorias no identificadas"
            raise ValueError(
                f"El archivo no cumple con las hojas obligatorias para '{specialty_name}'. "
                f"Faltan: {missing_text}."
            )

        return validation_result

    # =============================
    # RESOLUCIÓN DE ESPECIALIDAD
    # =============================
    def _resolve_specialty_processor(
        self,
        specialty_name: str,
        doctor_name: str = "",
    ) -> type:
        ficha = buscar_especialidad(specialty_name)
        if ficha is None:
            raise NotImplementedError(
                f"Aún no está integrada la ejecución real para la especialidad '{specialty_name}'."
            )
        return ficha.cargar_clase()

    # =============================
    # ARCHIVO DE SALIDA
    # =============================
    def _resolve_output_file(
        self,
        output_dir: Path,
        output_filename: str,
    ) -> Path:
        safe_name = output_filename.strip()
        if not safe_name:
            raise ValueError("El nombre del archivo de salida está vacío.")
        if not safe_name.lower().endswith(".xlsx"):
            safe_name += ".xlsx"
        return output_dir / safe_name

    # =============================
    # MÉTRICAS
    # =============================
    def _collect_real_metrics(
        self,
        specialty_name: str,
        doctor_name: str,
        processor_instance: Any,
        output_file: str,
    ) -> dict[str, Any]:
        # Cada especialidad entrega su propio resumen (registros, no facturables, hojas generadas).
        return processor_instance.resumen_metricas(output_file)

    # =============================
    # RESULTADO FINAL
    # =============================
    def _build_result(
        self,
        specialty_name: str,
        doctor_name: str,
        input_file: str,
        output_file: str,
        specialty_result: dict[str, Any],
        validation_result: dict[str, Any] | None = None,
    ) -> ProcessResult:
        registros = int(specialty_result.get("registros", 0))
        no_facturables = int(specialty_result.get("no_facturables", 0))
        hojas_generadas = list(specialty_result.get("hojas_generadas", []))

        summary_lines = [f"Especialidad: {specialty_name}"]

        if doctor_name.strip():
            summary_lines.append(f"Médico: {doctor_name}")

        summary_lines.extend(
            [
                f"Archivo entrada: {input_file}",
                f"Archivo generado: {output_file}",
                f"Registros procesados: {registros}",
                f"No facturables: {no_facturables}",
                f"Hojas generadas: {', '.join(hojas_generadas) if hojas_generadas else 'N/A'}",
            ]
        )

        if "pre_count" in specialty_result:
            summary_lines.append(f"Registros PRE: {int(specialty_result['pre_count'])}")
        if "pendientes_count" in specialty_result:
            summary_lines.append(f"Pendientes por facturar: {int(specialty_result['pendientes_count'])}")
        if "observacion_count" in specialty_result:
            summary_lines.append(f"Registros OBSERVACION: {int(specialty_result['observacion_count'])}")

        if validation_result:
            detected = validation_result.get("detected_sheets", [])
            summary_lines.append(
                f"Hojas detectadas en entrada: {', '.join(detected) if detected else 'N/A'}"
            )

        summary_lines.append("Estado: Finalizado correctamente")

        return ProcessResult(
            success=True,
            specialty=specialty_name,
            doctor=doctor_name,
            input_file=input_file,
            output_file=output_file,
            registros=registros,
            no_facturables=no_facturables,
            hojas_generadas=hojas_generadas,
            summary="\n".join(summary_lines),
            error="",
        )

    # =============================
    # PROGRESO
    # =============================
    def _report(
        self,
        callback: ProgressCallback | None,
        percent: int,
        message: str,
    ) -> None:
        if callback:
            callback(percent, message)

    def _forward_specialty_log(
        self,
        callback: ProgressCallback | None,
        porcentaje_actual: int,
        *args,
    ) -> None:
        """Reenvía un mensaje de la especialidad a la interfaz.

        La especialidad envía solo el texto; el porcentaje es el del paso en curso.
        Si algún módulo envía (porcentaje, texto) se respeta ese porcentaje.
        """
        if not callback:
            return

        if len(args) == 1:
            callback(porcentaje_actual, str(args[0]))
            return

        if len(args) >= 2:
            try:
                percent = int(args[0])
            except Exception:
                percent = porcentaje_actual
            if percent <= 0:
                percent = porcentaje_actual
            callback(percent, str(args[1]))
            return

        callback(porcentaje_actual, "Procesando...")
