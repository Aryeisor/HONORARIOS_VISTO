from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Callable

from honorarios_app.config.specialty_requirements import (
    specialty_requires_doctor,
    validate_workbook_for_specialty,
)
from honorarios_app.specialties.cardiosync import CardiosyncVistos
from honorarios_app.specialties.nefrologia import NefrologiaVistos
from honorarios_app.specialties.neumologia import NeumologiaVistos
from honorarios_app.specialties.neurocirugia import NeurocirugiaVistos
from honorarios_app.specialties.pediatria import PediatriaVistos
from honorarios_app.specialties.urology import UrologyVistos
from honorarios_app.specialties.medicina_interna.consultorio_lamar import (
    ConsultorioLamarVistos,
)
from honorarios_app.specialties.medicina_interna.fabian_meneses import (
    FabianMenesesVistos,
)
from honorarios_app.specialties.medicina_interna.marcos_garcia import (
    MarcosGarciaVistos,
)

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

            self._report(progress_callback, 15, "Validando estructura del archivo")
            validation_result = self._validate_input_workbook(
                specialty_name=specialty_name,
                input_file=input_path,
            )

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

            processor_instance = processor_class(
                input_path=str(input_path),
                output_path=str(generated_file),
                progress_cb=lambda *args: self._forward_specialty_log(progress_callback, *args),
            )

            processor_instance.process()

            self._report(progress_callback, 85, "Recolectando métricas del procesamiento")
            specialty_result = self._collect_real_metrics(
                specialty_name=specialty_name,
                doctor_name=doctor_name,
                processor_instance=processor_instance,
                output_file=str(generated_file),
            )

            self._report(progress_callback, 95, "Construyendo resumen final")
            result = self._build_result(
                specialty_name=specialty_name,
                doctor_name=doctor_name,
                input_file=str(input_path),
                output_file=str(generated_file),
                specialty_result=specialty_result,
                validation_result=validation_result,
            )

            self._report(progress_callback, 100, "Proceso finalizado")
            return result

        except Exception as exc:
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
                error=str(exc),
            )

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
        normalized = specialty_name.strip().upper()

        if normalized in {"NEUROCIRUGÍA", "NEUROCIRUGIA"}:
            return NeurocirugiaVistos

        if normalized == "CARDIOSYNC":
            return CardiosyncVistos

        if normalized in {"PEDIATRÍA", "PEDIATRIA"}:
            return PediatriaVistos

        if normalized in {"NEFROLOGÍA", "NEFROLOGIA"}:
            return NefrologiaVistos

        if normalized in {"NEUMOLOGÍA", "NEUMOLOGIA"}:
            return NeumologiaVistos

        if normalized in {"UROLOGY", "UROLOGIA", "UROLOGÍA"}:
            return UrologyVistos

        if normalized == "MEDICINA INTERNA":
            doctor_norm = self._normalize_doctor_name(doctor_name)

            mapping = {
                "CONSULTORIO LAMAR": ConsultorioLamarVistos,
                "FABIAN MENESES": FabianMenesesVistos,
                "MARCOS GARCIA": MarcosGarciaVistos,
            }

            processor_class = mapping.get(doctor_norm)
            if processor_class is None:
                if doctor_norm in {"LUIS RODRIGUEZ", "LUIS RODRIGUES"}:
                    raise NotImplementedError(
                        "Luis Rodriguez aún no está integrado en el backend de Medicina Interna."
                    )
                raise NotImplementedError(
                    f"No hay implementación para el médico '{doctor_name}' en Medicina Interna."
                )
            return processor_class

        raise NotImplementedError(
            f"Aún no está integrada la ejecución real para la especialidad '{specialty_name}'."
        )

    def _normalize_doctor_name(self, doctor_name: str) -> str:
        return (
            doctor_name.strip()
            .upper()
            .replace("Á", "A")
            .replace("É", "E")
            .replace("Í", "I")
            .replace("Ó", "O")
            .replace("Ú", "U")
        )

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
        normalized = specialty_name.strip().upper()

        if normalized in {"NEUROCIRUGÍA", "NEUROCIRUGIA"}:
            return self._collect_neurocirugia_metrics(processor_instance, output_file)

        if normalized == "CARDIOSYNC":
            return self._collect_cardiosync_metrics(processor_instance, output_file)

        if normalized in {"PEDIATRÍA", "PEDIATRIA"}:
            return self._collect_pediatria_metrics(processor_instance, output_file)

        if normalized in {"NEFROLOGÍA", "NEFROLOGIA"}:
            return self._collect_nefrologia_metrics(processor_instance, output_file)

        if normalized in {"NEUMOLOGÍA", "NEUMOLOGIA"}:
            return self._collect_neumologia_metrics(processor_instance, output_file)

        if normalized in {"UROLOGY", "UROLOGIA", "UROLOGÍA"}:
            return self._collect_urology_metrics(processor_instance, output_file)

        if normalized == "MEDICINA INTERNA":
            return self._collect_medicina_interna_metrics(
                doctor_name=doctor_name,
                processor_instance=processor_instance,
                output_file=output_file,
            )

        raise NotImplementedError(
            f"No hay recolección de métricas implementada para '{specialty_name}'."
        )

    def _collect_neurocirugia_metrics(
        self,
        processor_instance: Any,
        output_file: str,
    ) -> dict[str, Any]:
        registros = len(processor_instance.df_sheet2) if hasattr(processor_instance, "df_sheet2") else 0

        no_fact_cir = 0
        if hasattr(processor_instance, "df_cirugia") and not processor_instance.df_cirugia.empty:
            if "OBSERVACION GENERAL" in processor_instance.df_cirugia.columns:
                no_fact_cir = int(
                    processor_instance.df_cirugia["OBSERVACION GENERAL"]
                    .astype(str)
                    .str.contains("NO FACTURABLE", na=False)
                    .sum()
                )

        no_fact_inter = 0
        if hasattr(processor_instance, "df_inter") and not processor_instance.df_inter.empty:
            if "OBSERVACION GENERAL" in processor_instance.df_inter.columns:
                no_fact_inter = int(
                    processor_instance.df_inter["OBSERVACION GENERAL"]
                    .astype(str)
                    .str.contains(
                        "REALIZO PROCEDIMIENTO QUIRURGICO|SOLICITO PROCEDIMIENTO QUIRURGICO",
                        na=False,
                        regex=True,
                    )
                    .sum()
                )

        hojas_generadas = [
            "DUPLICADOS",
            "ANULADOS",
            "sheet(2)",
            "PRE CIRUGIA",
            "CIRUGIA",
            "PRE INTERCONSULTAS",
            "INTERCONSULTAS Y EVOLUCIONES",
            "PENDIENTES X FACT",
        ]

        if hasattr(processor_instance, "df_hosvi") and not processor_instance.df_hosvi.empty:
            hojas_generadas.insert(3, "HOSVIREPORT")

        return {
            "registros": registros,
            "no_facturables": no_fact_cir + no_fact_inter,
            "hojas_generadas": hojas_generadas,
            "output_file_name": Path(output_file).name,
        }

    def _collect_cardiosync_metrics(
        self,
        processor_instance: Any,
        output_file: str,
    ) -> dict[str, Any]:
        registros = len(processor_instance.df_sheet2) if hasattr(processor_instance, "df_sheet2") else 0

        part_cons = 0
        if hasattr(processor_instance, "df_out_consulta") and not processor_instance.df_out_consulta.empty:
            if "EPS" in processor_instance.df_out_consulta.columns:
                part_cons = int(
                    processor_instance.df_out_consulta["EPS"]
                    .astype(str)
                    .str.contains("PARTICULAR", na=False)
                    .sum()
                )

        part_disp = 0
        if hasattr(processor_instance, "df_out_dispositivos") and not processor_instance.df_out_dispositivos.empty:
            if "EPS" in processor_instance.df_out_dispositivos.columns:
                part_disp = int(
                    processor_instance.df_out_dispositivos["EPS"]
                    .astype(str)
                    .str.contains("PARTICULAR", na=False)
                    .sum()
                )

        hojas_generadas = [
            "DUPLICADOS",
            "ANULADOS",
            "sheet(2)",
            "PRE CONSULTA",
            "PRE DISPOSITIVOS",
            "consulta",
            "revision dispositivos",
            "PARTICULARES",
            "PENDIENTES X FACT",
            "PEDIR FACT",
        ]

        return {
            "registros": registros,
            "no_facturables": part_cons + part_disp,
            "hojas_generadas": hojas_generadas,
            "output_file_name": Path(output_file).name,
        }

    def _collect_pediatria_metrics(
        self,
        processor_instance: Any,
        output_file: str,
    ) -> dict[str, Any]:
        registros = len(processor_instance.df_sheet2) if hasattr(processor_instance, "df_sheet2") else 0

        no_fact_cons = 0
        if hasattr(processor_instance, "df_out_cons") and not processor_instance.df_out_cons.empty:
            if "OBSERVACION" in processor_instance.df_out_cons.columns:
                no_fact_cons = int(
                    processor_instance.df_out_cons["OBSERVACION"]
                    .astype(str)
                    .str.contains("NO SE LIQUIDA|POSTOPERATORIO", case=False, na=False)
                    .sum()
                )

        no_fact_inter = 0
        if hasattr(processor_instance, "df_out_inter") and not processor_instance.df_out_inter.empty:
            if "OBSERVACION" in processor_instance.df_out_inter.columns:
                no_fact_inter = int(
                    processor_instance.df_out_inter["OBSERVACION"]
                    .astype(str)
                    .str.contains("NO SE LIQUIDA|POSTOPERATORIO", case=False, na=False)
                    .sum()
                )

        hojas_generadas = [
            "sheet(2)",
            "DUPLICADOS",
            "ANULADOS",
            getattr(processor_instance, "OUT_PRE_PROC", "PRE PROCEDIMIENTOS"),
            "COMPROBANTE",
            getattr(processor_instance, "OUT_PROC", "PROCEDIMIENTOS"),
            getattr(processor_instance, "OUT_PRE_CONS", "PRE CONSULTAS"),
            getattr(processor_instance, "OUT_CONS", "CONSULTA"),
            getattr(processor_instance, "OUT_PRE_INTER", "PRE INTERCONSULTAS"),
            getattr(processor_instance, "OUT_INTER", "INTERCONSULTAS"),
            "PENDIENTES X FACT",
        ]

        return {
            "registros": registros,
            "no_facturables": no_fact_cons + no_fact_inter,
            "hojas_generadas": hojas_generadas,
            "output_file_name": Path(output_file).name,
        }

    def _collect_nefrologia_metrics(
        self,
        processor_instance: Any,
        output_file: str,
    ) -> dict[str, Any]:
        registros = len(processor_instance.df_sheet2) if hasattr(processor_instance, "df_sheet2") else 0
        pendientes_count = len(processor_instance.df_pendientes) if hasattr(processor_instance, "df_pendientes") and processor_instance.df_pendientes is not None else 0
        pre_count = 0
        if hasattr(processor_instance, "df_pre") and processor_instance.df_pre is not None and not processor_instance.df_pre.empty:
            pre_count = max(len(processor_instance.df_pre) - 1, 0)

        hojas_generadas = [
            "SIN NOMBRE",
            "AMARILLO",
            "DUPLICADOS",
            "ANULADOS",
            "sheet(2)",
            "PRE",
            "PENDIENTES X FACT",
            "RELACION MEDICO",
        ]

        return {
            "registros": registros,
            "no_facturables": pendientes_count,
            "hojas_generadas": hojas_generadas,
            "output_file_name": Path(output_file).name,
            "pre_count": pre_count,
            "pendientes_count": pendientes_count,
        }

    def _collect_neumologia_metrics(
        self,
        processor_instance: Any,
        output_file: str,
    ) -> dict[str, Any]:
        registros = len(processor_instance.df_sheet2) if hasattr(processor_instance, "df_sheet2") else 0
        pendientes_count = len(processor_instance.df_pendientes) if hasattr(processor_instance, "df_pendientes") and processor_instance.df_pendientes is not None else 0
        observacion_count = len(processor_instance.df_observacion) if hasattr(processor_instance, "df_observacion") and processor_instance.df_observacion is not None else 0
        pre_count = len(processor_instance.df_pre) if hasattr(processor_instance, "df_pre") and processor_instance.df_pre is not None else 0

        hojas_generadas = [
            "SIN NOMBRE",
            "DUPLICADOS",
            "ANULADOS",
            "sheet(2)",
            "PRE",
            "PENDIENTES X FACT",
            "OBSERVACION",
            "RELACION MEDICO",
        ]

        return {
            "registros": registros,
            "no_facturables": pendientes_count + observacion_count,
            "hojas_generadas": hojas_generadas,
            "output_file_name": Path(output_file).name,
            "pre_count": pre_count,
            "pendientes_count": pendientes_count,
            "observacion_count": observacion_count,
        }

    def _collect_urology_metrics(
        self,
        processor_instance: Any,
        output_file: str,
    ) -> dict[str, Any]:
        registros = len(processor_instance.df_pre) if hasattr(processor_instance, "df_pre") and processor_instance.df_pre is not None else 0

        no_fact_inter = 0
        if hasattr(processor_instance, "df_out_interconsulta") and not processor_instance.df_out_interconsulta.empty:
            if "OBSERVACION" in processor_instance.df_out_interconsulta.columns:
                no_fact_inter = int(
                    processor_instance.df_out_interconsulta["OBSERVACION"]
                    .astype(str)
                    .str.contains("NO FACTURABLE", case=False, na=False)
                    .sum()
                )

        no_fact_seg = 0
        if hasattr(processor_instance, "df_out_seguimiento") and not processor_instance.df_out_seguimiento.empty:
            if "OBSERVACION" in processor_instance.df_out_seguimiento.columns:
                no_fact_seg = int(
                    processor_instance.df_out_seguimiento["OBSERVACION"]
                    .astype(str)
                    .str.contains("NO FACTURABLE", case=False, na=False)
                    .sum()
                )

        no_fact_cons = 0
        if hasattr(processor_instance, "df_out_consulta") and not processor_instance.df_out_consulta.empty:
            if "OBSERVACION" in processor_instance.df_out_consulta.columns:
                no_fact_cons = int(
                    processor_instance.df_out_consulta["OBSERVACION"]
                    .astype(str)
                    .str.contains("NO FACTURABLE", case=False, na=False)
                    .sum()
                )

        pendientes_count = 0
        if hasattr(processor_instance, "df_pendientes") and processor_instance.df_pendientes is not None and not processor_instance.df_pendientes.empty:
            pendientes_count = int(
                processor_instance.df_pendientes["TIPO"].astype(str).eq("DATA").sum()
                if "TIPO" in processor_instance.df_pendientes.columns
                else len(processor_instance.df_pendientes)
            )

        hojas_generadas = [
            "ANULADOS",
            "DUPLICADOS",
            "PRE UROLOGY",
            "COMPROBANTE",
            "CIRUGIA",
            "PRE CIRUGIA",
            "INTERCONSULTA",
            "PRE INTERCONSULTAS",
            "SEGUIMIENTO",
            "PRE SEGUIMIENTO",
            "CONSULTA EXTERNA",
            "PRE CONSULTA EXTERNA",
            "PENDIENTES X FACT",
            "TOTAL",
        ]

        return {
            "registros": registros,
            "no_facturables": no_fact_inter + no_fact_seg + no_fact_cons,
            "hojas_generadas": hojas_generadas,
            "output_file_name": Path(output_file).name,
            "pendientes_count": pendientes_count,
        }

    def _collect_medicina_interna_metrics(
        self,
        doctor_name: str,
        processor_instance: Any,
        output_file: str,
    ) -> dict[str, Any]:
        registros = len(processor_instance.df_sheet2) if hasattr(processor_instance, "df_sheet2") else 0
        pre_count = len(processor_instance.df_pre) if hasattr(processor_instance, "df_pre") and processor_instance.df_pre is not None else 0
        pendientes_count = len(processor_instance.df_pendientes) if hasattr(processor_instance, "df_pendientes") and processor_instance.df_pendientes is not None else 0

        hojas_generadas = [
            "SIN NOMBRE",
            "DUPLICADOS",
            "ANULADOS",
            "sheet(2)",
            "PRE",
            "PENDIENTES X FACT",
            "RELACION MEDICO",
        ]

        return {
            "registros": registros,
            "no_facturables": pendientes_count,
            "hojas_generadas": hojas_generadas,
            "output_file_name": Path(output_file).name,
            "pre_count": pre_count,
            "pendientes_count": pendientes_count,
            "doctor_name": doctor_name,
        }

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
        *args,
    ) -> None:
        if not callback:
            return

        if len(args) == 1:
            callback(60, str(args[0]))
            return

        if len(args) >= 2:
            percent = args[0]
            message = str(args[1])
            try:
                percent = int(percent)
            except Exception:
                percent = 60
            callback(percent, message)
            return

        callback(60, "Procesando...")