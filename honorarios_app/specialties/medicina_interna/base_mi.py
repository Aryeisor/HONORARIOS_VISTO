import re
from datetime import datetime
from typing import Dict, List, Optional

import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from honorarios_app.specialties.base_vistos import BaseVistos


class BaseMedicinaInterna(BaseVistos):
    """
    Base común para Medicina Interna.
    Centraliza la carga, limpieza, parsing de RELACION MEDICO,
    estilos de exportación y helpers reutilizables por cada médico.
    """

    SHEET_RELACION = "RELACION MEDICO"
    SHEET_SIN_NOMBRE = "SIN NOMBRE"
    SHEET_DUPLICADOS = "DUPLICADOS"
    SHEET_ANULADOS = "ANULADOS"
    SHEET_DEPURADA = "sheet(2)"
    SHEET_PRE = "PRE"
    SHEET_PENDIENTES = "PENDIENTES X FACT"
    SHEET_RELACION_OUT = "RELACION MEDICO"

    def __init__(self, input_path, output_path, progress_cb=None):
        super().__init__(input_path, output_path, progress_cb)

        self.sheet_main_name: Optional[str] = None
        self.sheet_relacion_name: Optional[str] = None

        self.colmap_main: Dict[str, str] = {}
        self.colmap_rel: Dict[str, str] = {}

        self.month: Optional[int] = None
        self.year: Optional[int] = None

        self.df_relacion_parseada = pd.DataFrame()
        self.df_pre_match = pd.DataFrame()
        self.df_facturados_sin_relacion = pd.DataFrame()

    # =========================================================
    # FLUJO BASE
    # =========================================================

    def process(self):
        self._log("Iniciando procesamiento Medicina Interna...")

        self.load_data()
        self.process_sin_nombre()
        self.process_anulados()
        self.process_duplicados()
        self.build_sheet2()
        self.parse_relacion_medico()
        self.build_pre()
        self.build_pendientes()
        self.build_observacion()
        self.export()

        self._log("Proceso finalizado correctamente.")

    # =========================================================
    # CARGA
    # =========================================================

    def load_data(self):
        self._log("Cargando archivo Excel...")

        xls = pd.ExcelFile(self.input_path)
        sheet_names = xls.sheet_names

        self.sheet_relacion_name = self._find_relacion_sheet(sheet_names)
        if not self.sheet_relacion_name:
            raise ValueError(
                f"No se encontró la hoja obligatoria '{self.SHEET_RELACION}'."
            )

        self.sheet_main_name = self._find_main_sheet(sheet_names)
        if not self.sheet_main_name:
            raise ValueError(
                "No se encontró la hoja principal del archivo. "
                "Debe existir una hoja distinta de RELACION MEDICO."
            )

        self.df_relacion = pd.read_excel(
            self.input_path,
            sheet_name=self.sheet_relacion_name,
            header=None,
        )

        df_main_raw = pd.read_excel(
            self.input_path,
            sheet_name=self.sheet_main_name,
            header=None,
        )

        header_idx = self._find_main_header_row(df_main_raw)
        if header_idx is None:
            raise ValueError(
                "No se pudo identificar el encabezado real de la hoja principal."
            )

        self.df_main = pd.read_excel(
            self.input_path,
            sheet_name=self.sheet_main_name,
            header=header_idx,
        )
        self.df_main.columns = [self._clean_col_name(c) for c in self.df_main.columns]
        self.df_main = self.df_main.dropna(how="all").reset_index(drop=True)
        self.df_main["_source_row_id"] = range(len(self.df_main))

        self.colmap_main = self._resolve_main_columns(self.df_main.columns.tolist())
        self._infer_period_from_relacion()

        self._log(
            f"Hoja principal detectada: {self.sheet_main_name} | "
            f"Hoja relación: {self.sheet_relacion_name}"
        )

    def _find_relacion_sheet(self, sheet_names: List[str]) -> Optional[str]:
        for name in sheet_names:
            if self.SHEET_RELACION.upper() in self._safe_str(name).upper():
                return name
        return None

    def _find_main_sheet(self, sheet_names: List[str]) -> Optional[str]:
        candidates = []
        excluded = {
            self.SHEET_RELACION.upper(),
            self.SHEET_SIN_NOMBRE.upper(),
            self.SHEET_DUPLICADOS.upper(),
            self.SHEET_ANULADOS.upper(),
            self.SHEET_DEPURADA.upper(),
            self.SHEET_PRE.upper(),
            self.SHEET_PENDIENTES.upper(),
        }

        for name in sheet_names:
            normalized = self._safe_str(name).upper()
            if normalized not in excluded:
                candidates.append(name)

        return candidates[0] if candidates else None

    def _find_main_header_row(self, df_raw: pd.DataFrame) -> Optional[int]:
        for idx in range(min(len(df_raw), 40)):
            row_vals = [self._clean_col_name(v).upper() for v in df_raw.iloc[idx].tolist()]
            row_str = " | ".join(row_vals)

            has_fact = "NO FAC" in row_str or "FACTURA" in row_str
            has_id = "IDENTIFICACION PACIENTE" in row_str or "IDENTIFICACIÓN PACIENTE" in row_str
            has_nombre = "NOMBRE PACIENTE" in row_str or "PACIENTE" in row_str
            has_proc = (
                "PROCEDIMIENTO" in row_str
                or "CODIGO PROCEDIMIENTO" in row_str
                or "CÓDIGO PROCEDIMIENTO" in row_str
            )

            if has_fact and has_id and has_nombre and has_proc:
                return idx

        return None

    # =========================================================
    # EXCLUSIONES COMUNES
    # =========================================================

    def process_sin_nombre(self):
        self._log("Construyendo hoja SIN NOMBRE...")

        id_col = self.colmap_main["identificacion"]
        nombre_col = self.colmap_main["nombre"]

        mask = (
            self.df_main[id_col].isna()
            | (self.df_main[id_col].astype(str).str.strip() == "")
            | self.df_main[nombre_col].isna()
            | (self.df_main[nombre_col].astype(str).str.strip() == "")
        )

        self.df_sin_nombre = self.df_main.loc[mask].copy()

    def process_anulados(self):
        raise NotImplementedError

    def process_duplicados(self):
        raise NotImplementedError

    def build_sheet2(self):
        self._log("Construyendo hoja sheet(2)...")

        self.df_sheet2 = self._get_working_base_excluding(
            [self.df_sin_nombre, self.df_anulados, self.df_duplicados]
        )

    # =========================================================
    # RELACION MEDICO
    # =========================================================

    def parse_relacion_medico(self):
        self._log("Parseando RELACION MEDICO...")

        header_idx = self._find_relacion_header_row(self.df_relacion)
        if header_idx is None:
            raise ValueError(
                "No se pudo identificar el encabezado de la hoja RELACION MEDICO."
            )

        raw = self.df_relacion.iloc[header_idx:].copy()
        raw.columns = raw.iloc[0]
        raw = raw.iloc[1:].reset_index(drop=True)
        raw.columns = [self._clean_col_name(c) for c in raw.columns]
        raw = raw.dropna(how="all").reset_index(drop=True)

        self.colmap_rel = self._resolve_relacion_columns(raw.columns.tolist())

        fecha_col = self.colmap_rel["fecha"]
        doc_col = self.colmap_rel["documento"]
        nombre_col = self.colmap_rel["nombre"]
        empresa_col = self.colmap_rel.get("empresa")

        rows = []
        for _, r in raw.iterrows():
            fecha_val = pd.to_datetime(r.get(fecha_col), errors="coerce", dayfirst=True)
            doc_val = self._normalize_id(r.get(doc_col))
            nombre_val = self._safe_str(r.get(nombre_col)).upper()
            empresa_val = self._safe_str(r.get(empresa_col)) if empresa_col else ""

            if not doc_val and not nombre_val:
                continue
            if pd.isna(fecha_val):
                continue

            rows.append(
                {
                    "FECHA": fecha_val.normalize(),
                    "DOCUMENTO": doc_val,
                    "PACIENTE": nombre_val,
                    "EMPRESA": empresa_val,
                }
            )

        self.df_relacion_parseada = pd.DataFrame(rows)
        if self.df_relacion_parseada.empty:
            self.df_relacion_parseada = pd.DataFrame(
                columns=["FECHA", "DOCUMENTO", "PACIENTE", "EMPRESA"]
            )
            return

        self.df_relacion_parseada = self.df_relacion_parseada.drop_duplicates(
            subset=["FECHA", "DOCUMENTO", "PACIENTE", "EMPRESA"]
        ).sort_values(["PACIENTE", "FECHA", "DOCUMENTO"]).reset_index(drop=True)

    def _find_relacion_header_row(self, df: pd.DataFrame) -> Optional[int]:
        for idx in range(min(len(df), 30)):
            row_vals = [self._clean_col_name(v).upper() for v in df.iloc[idx].tolist()]
            row_str = " | ".join(row_vals)
            if "FECHA" in row_str and "DOCUMENTO" in row_str and "PACIENTE" in row_str:
                return idx
        return 0

    # =========================================================
    # OUTPUTS FINALES COMUNES
    # =========================================================

    def build_observacion(self):
        self.df_observacion = pd.DataFrame()

    def export(self):
        self._log("Exportando archivo final...")

        relacion_export = self._build_relacion_export_with_summary()

        with pd.ExcelWriter(self.output_path, engine="openpyxl") as writer:
            self._prepare_output_df(self.df_sin_nombre).to_excel(
                writer, sheet_name=self.SHEET_SIN_NOMBRE, index=False
            )
            self._prepare_output_df(self.df_duplicados).to_excel(
                writer, sheet_name=self.SHEET_DUPLICADOS, index=False
            )
            self._prepare_output_df(self.df_anulados).to_excel(
                writer, sheet_name=self.SHEET_ANULADOS, index=False
            )
            self._prepare_output_df(self.df_sheet2).to_excel(
                writer, sheet_name=self.SHEET_DEPURADA, index=False
            )
            self._build_pre_export().to_excel(
                writer, sheet_name=self.SHEET_PRE, index=False
            )
            self._prepare_output_df(self.df_pendientes).to_excel(
                writer, sheet_name=self.SHEET_PENDIENTES, index=False
            )
            relacion_export.to_excel(
                writer,
                sheet_name=self.SHEET_RELACION_OUT,
                index=False,
                header=False,
            )

            workbook = writer.book
            for sheet_name in [
                self.SHEET_PRE,
                self.SHEET_PENDIENTES,
                self.SHEET_RELACION_OUT,
            ]:
                ws = workbook[sheet_name]
                self._apply_pro_style(ws)

    def _build_relacion_export_with_summary(self) -> pd.DataFrame:
        base = self.df_relacion.copy()

        total_relacion = len(self.df_relacion_parseada)
        total_pre = len(self.df_pre_match) if self.df_pre_match is not None else 0
        total_pendientes = len(self.df_pendientes) if self.df_pendientes is not None else 0
        diff = total_relacion - (total_pre + total_pendientes)

        summary_rows = [
            ["", "", "", "", ""],
            ["RELACION MEDICO", total_relacion, "", "", ""],
            ["PRE", total_pre, "", "", ""],
            ["PENDIENTES X FACT", total_pendientes, "", "", ""],
            ["DIF", diff, "", "", ""],
        ]

        summary_df = pd.DataFrame(summary_rows)
        return pd.concat([base, summary_df], ignore_index=True)

    # =========================================================
    # HELPERS COMUNES
    # =========================================================

    def _prepare_output_df(self, df: Optional[pd.DataFrame]) -> pd.DataFrame:
        if df is None or df.empty:
            return pd.DataFrame()
        cols = [c for c in df.columns if not str(c).startswith("_")]
        return df[cols].copy()

    def _build_pre_export(self) -> pd.DataFrame:
        columns = [
            "NOMBRE PACIENTE",
            "IDENTIFICACION",
            "NO FACT",
            "PROCEDIMIENTO",
            "FECHA DEL SERVICIO",
            "VALOR",
        ]

        pre_export = self.df_pre.copy() if self.df_pre is not None else pd.DataFrame(columns=columns)
        if pre_export.empty:
            pre_export = pd.DataFrame(columns=columns)
        else:
            pre_export = pre_export.sort_values(
                ["NOMBRE PACIENTE", "FECHA DEL SERVICIO", "NO FACT", "PROCEDIMIENTO"],
                na_position="last",
            ).reset_index(drop=True)

        total_valor = pd.to_numeric(
            pre_export.get("VALOR", pd.Series(dtype=float)),
            errors="coerce"
        ).fillna(0).sum()

        total_row = {
            "NOMBRE PACIENTE": "TOTAL",
            "IDENTIFICACION": "",
            "NO FACT": "",
            "PROCEDIMIENTO": "",
            "FECHA DEL SERVICIO": "",
            "VALOR": total_valor,
        }

        return pd.concat([pre_export, pd.DataFrame([total_row])], ignore_index=True)

    def _get_working_base_excluding(self, dfs_to_exclude: List[Optional[pd.DataFrame]]) -> pd.DataFrame:
        work = self.df_main.copy()

        exclude_ids = set()
        for df in dfs_to_exclude:
            if df is None or df.empty:
                continue
            if "_source_row_id" in df.columns:
                exclude_ids.update(df["_source_row_id"].dropna().tolist())
            else:
                exclude_ids.update(df.index.tolist())

        return work.loc[~work["_source_row_id"].isin(exclude_ids)].copy()

    def _find_matching_column(self, columns: List[str], aliases: List[str]) -> Optional[str]:
        normalized = {self._clean_col_name(c).upper(): c for c in columns}

        for alias in aliases:
            alias_norm = self._clean_col_name(alias).upper()
            for norm_col, original_col in normalized.items():
                if alias_norm == norm_col:
                    return original_col

        for alias in aliases:
            alias_norm = self._clean_col_name(alias).upper()
            for norm_col, original_col in normalized.items():
                if alias_norm in norm_col:
                    return original_col

        return None

    def _resolve_main_columns(self, columns: List[str]) -> Dict[str, str]:
        aliases = {
            "factura": ["NO FAC", "FACTURA", "NRO FACTURA", "NUMERO FACTURA"],
            "identificacion": [
                "IDENTIFICACION PACIENTE",
                "IDENTIFICACIÓN PACIENTE",
                "DOCUMENTO PACIENTE",
                "CEDULA PACIENTE",
                "CÉDULA PACIENTE",
            ],
            "nombre": ["NOMBRE PACIENTE", "PACIENTE", "NOMBRES Y APELLIDOS"],
            "procedimiento": [
                "PROCEDIMIENTO",
                "DESCRIPCION PROCEDIMIENTO",
                "DESCRIPCIÓN PROCEDIMIENTO",
                "SERVICIO",
            ],
            "codigo_procedimiento": [
                "CODIGO PROCEDIMIENTO",
                "CÓDIGO PROCEDIMIENTO",
                "CODIGO",
                "CUPS",
            ],
            "fecha_servicio": [
                "FECHA DEL SERVICIO",
                "FECHA SERVICIO",
                "F. SERVICIO",
            ],
            "saldo": ["SALDO", "VALOR SALDO", "VR SALDO", "VALOR"],
            "contrato": ["CONTRATO", "ENTIDAD", "EMPRESA"],
        }

        resolved = {}
        for key, alias_list in aliases.items():
            col = self._find_matching_column(columns, alias_list)
            if not col and key != "contrato":
                raise ValueError(
                    f"No se pudo identificar la columna requerida '{key}'. Columnas detectadas: {columns}"
                )
            resolved[key] = col

        return resolved

    def _resolve_relacion_columns(self, columns: List[str]) -> Dict[str, str]:
        aliases = {
            "fecha": ["FECHA"],
            "documento": ["DOCUMENTO", "IDENTIFICACION", "IDENTIFICACIÓN", "CEDULA", "CÉDULA"],
            "nombre": ["PACIENTE", "NOMBRE PACIENTE", "NOMBRES Y APELLIDOS"],
            "empresa": ["EMPRESA", "ENTIDAD", "EPS", "ASEGURADORA"],
        }

        resolved = {}
        for key, alias_list in aliases.items():
            col = self._find_matching_column(columns, alias_list)
            if not col and key != "empresa":
                raise ValueError(
                    f"No se pudo identificar la columna requerida '{key}' en RELACION MEDICO. Columnas detectadas: {columns}"
                )
            resolved[key] = col

        return resolved

    def _infer_period_from_relacion(self):
        if self.df_relacion is None or self.df_relacion.empty:
            self.month = datetime.now().month
            self.year = datetime.now().year
            return

        rows_as_text = self.df_relacion.apply(
            lambda row: " ".join("" if pd.isna(v) else str(v) for v in row.tolist()),
            axis=1,
        ).tolist()

        joined = " ".join(rows_as_text).upper()

        month_patterns = [
            (r"\bENERO\b", 1),
            (r"\bFEBRERO\b", 2),
            (r"\bMARZO\b", 3),
            (r"\bABRIL\b", 4),
            (r"\bMAYO\b", 5),
            (r"\bJUNIO\b", 6),
            (r"\bJULIO\b", 7),
            (r"\bAGOSTO\b", 8),
            (r"\bSEPTIEMBRE\b", 9),
            (r"\bSETIEMBRE\b", 9),
            (r"\bOCTUBRE\b", 10),
            (r"\bNOVIEMBRE\b", 11),
            (r"\bDICIEMBRE\b", 12),
        ]

        found_month = None
        for pattern, month_num in month_patterns:
            if re.search(pattern, joined):
                found_month = month_num
                break

        year_match = re.search(r"\b(20\d{2})\b", joined)
        found_year = int(year_match.group(1)) if year_match else datetime.now().year

        self.month = found_month or datetime.now().month
        self.year = found_year

    def _normalize_name(self, value) -> str:
        txt = self._safe_str(value).upper()
        txt = re.sub(r"\s+", " ", txt)
        return txt.strip()

    def _normalize_invoice(self, value) -> str:
        txt = self._safe_str(value)
        if txt.endswith(".0"):
            txt = txt[:-2]
        return txt.strip()

    def _apply_pro_style(self, worksheet):
        header_fill = PatternFill("solid", fgColor="D9EAF7")
        total_fill = PatternFill("solid", fgColor="FFF2CC")
        thin = Side(style="thin", color="B7C9D6")

        worksheet.freeze_panes = "A2"
        if worksheet.max_row >= 1:
            worksheet.auto_filter.ref = worksheet.dimensions

        for row in worksheet.iter_rows():
            for cell in row:
                cell.alignment = Alignment(vertical="top", horizontal="left", wrap_text=True)
                cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)

        if worksheet.max_row >= 1:
            for cell in worksheet[1]:
                cell.font = Font(bold=True)
                cell.fill = header_fill

        if worksheet.title == self.SHEET_PRE:
            for row_idx in range(2, worksheet.max_row + 1):
                if worksheet.cell(row=row_idx, column=1).value == "TOTAL":
                    for cell in worksheet[row_idx]:
                        cell.font = Font(bold=True)
                        cell.fill = total_fill

        self._auto_adjust_columns(worksheet)

    def _auto_adjust_columns(self, worksheet):
        preferred_widths = {
            "A": 18,
            "B": 18,
            "C": 18,
            "D": 38,
            "E": 18,
            "F": 16,
        }

        for col in worksheet.columns:
            col_letter = col[0].column_letter
            max_length = 0
            for cell in col:
                if cell.value is not None:
                    max_length = max(max_length, len(str(cell.value)))
            adjusted_width = min(max(max_length + 3, preferred_widths.get(col_letter, 12)), 45)
            worksheet.column_dimensions[col_letter].width = adjusted_width

    def _clean_col_name(self, value) -> str:
        if pd.isna(value):
            return ""
        return re.sub(r"\s+", " ", str(value)).strip()