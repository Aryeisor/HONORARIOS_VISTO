# honorarios_app/specialties/nefrologia.py

import re
from datetime import datetime

import pandas as pd

from honorarios_app.specialties.base_vistos import BaseVistos


class NefrologiaVistos(BaseVistos):
    SHEET_RELACION_KEY = "RELACION MEDICO"

    SHEET_SIN_NOMBRE = "SIN NOMBRE"
    SHEET_AMARILLO = "AMARILLO"
    SHEET_DUPLICADOS = "DUPLICADOS"
    SHEET_ANULADOS = "ANULADOS"
    SHEET_DEPURADA = "sheet(2)"
    SHEET_PRE = "PRE"
    SHEET_PENDIENTES = "PENDIENTES X FACT"
    SHEET_RELACION_OUT = "RELACION MEDICO"

    VALOR_BASE = 37000

    def __init__(self, input_path, output_path, progress_cb=None):
        super().__init__(input_path, output_path, progress_cb)

        self.sheet_main_name = None
        self.sheet_relacion_name = None

        self.month = None
        self.year = None

        self.colmap_main = {}
        self.colmap_rel = {}

    # =========================================================
    # FLUJO PROPIO
    # =========================================================

    def process(self):
        self._log("Iniciando procesamiento...")

        self.load_data()

        self.process_sin_nombre()
        self.process_amarillo()
        self.process_anulados()
        self.process_duplicados()

        self.build_sheet2()
        self.parse_relacion_medico()
        self._mark_no_vistos()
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

        for s in sheet_names:
            if self.SHEET_RELACION_KEY in s.upper():
                self.sheet_relacion_name = s
                break

        if not self.sheet_relacion_name:
            raise ValueError("No se encontró hoja RELACION MEDICO.")

        main_candidates = [s for s in sheet_names if s != self.sheet_relacion_name]
        if not main_candidates:
            raise ValueError("No se encontró la hoja principal del archivo.")

        self.sheet_main_name = main_candidates[0]

        self.df_relacion = pd.read_excel(
            self.input_path,
            sheet_name=self.sheet_relacion_name,
            header=None,
        )

        raw = pd.read_excel(
            self.input_path,
            sheet_name=self.sheet_main_name,
            header=None,
        )

        header_idx = self._find_main_header_row(raw)
        self.df_main = pd.read_excel(
            self.input_path,
            sheet_name=self.sheet_main_name,
            header=header_idx,
        )

        self.df_main.columns = [self._clean_col_name(c) for c in self.df_main.columns]
        self.df_main["_source_row_id"] = range(len(self.df_main))

        self.colmap_main = self._resolve_main_columns(self.df_main.columns.tolist())
        self._infer_period_from_relacion()

    # =========================================================
    # HEADER DETECCIÓN
    # =========================================================

    def _find_main_header_row(self, df):
        for i in range(min(40, len(df))):
            row = " | ".join([str(x).upper() for x in df.iloc[i]])
            if "IDENTIFICACION" in row and "PACIENTE" in row:
                return i
        return 0

    # =========================================================
    # EXCLUSIONES
    # =========================================================

    def process_sin_nombre(self):
        tip = self.colmap_main["tip_id"]
        idc = self.colmap_main["identificacion"]
        nom = self.colmap_main["nombre"]

        self.df_sin_nombre = self.df_main[
            self.df_main[tip].isna()
            | self.df_main[idc].isna()
            | self.df_main[nom].isna()
        ].copy()

    def process_amarillo(self):
         self.df_amarillo = pd.DataFrame(
        columns=self.df_main.columns
        )

    def process_anulados(self):
        base = self._get_working_base_excluding(
            [self.df_sin_nombre, self.df_amarillo]
        )

        fac = self.colmap_main["factura"]
        idc = self.colmap_main["identificacion"]
        proc = self.colmap_main["codigo_procedimiento"]
        saldo = self.colmap_main["saldo"]

        tmp = base.copy()
        tmp["_key"] = (
            tmp[fac].astype(str).str.strip()
            + "|"
            + tmp[idc].astype(str).str.strip()
            + "|"
            + tmp[proc].astype(str).str.strip()
        )

        tmp["_saldo_num"] = pd.to_numeric(tmp[saldo], errors="coerce").fillna(0)

        grp = tmp.groupby("_key")["_saldo_num"].agg(
            total="sum",
            min_val="min",
            max_val="max",
            count="count",
        )

        anul_keys = grp[
            (grp["total"].round(2) == 0)
            & (grp["min_val"] < 0)
            & (grp["max_val"] > 0)
        ].index

        self.df_anulados = tmp[tmp["_key"].isin(anul_keys)].copy()

    def process_duplicados(self):
        base = self._get_working_base_excluding(
            [self.df_sin_nombre, self.df_amarillo, self.df_anulados]
        )

        id_col = self.colmap_main["identificacion"]
        proc = self.colmap_main["codigo_procedimiento"]
        fecha = self.colmap_main["fecha_servicio"]

        tmp = base.copy()
        tmp["_id"] = tmp[id_col].apply(self._normalize_id_value)
        tmp["_proc"] = tmp[proc].astype(str).str.strip()
        tmp["_fecha"] = pd.to_datetime(tmp[fecha], errors="coerce").dt.normalize()

        dup1 = tmp.duplicated(["_id", "_proc", "_fecha"])
        tmp2 = tmp[~dup1]
        dup2 = tmp2.duplicated(["_id", "_fecha"])

        self.df_duplicados = pd.concat(
            [tmp[dup1], tmp2[dup2]], ignore_index=True
        )

    def build_sheet2(self):

        self.df_sheet2 = self._get_working_base_excluding(
            [
                self.df_sin_nombre,
                self.df_amarillo,
                self.df_duplicados,
                self.df_anulados,
            ]
        )

        # ==========================================
        # BANDERA PACIENTES NO VISTOS
        # ==========================================

        self.df_sheet2["NO_VISTO"] = False

    # =========================================================
    # RELACION
    # =========================================================

    def parse_relacion_medico(self):
        start = self._find_relacion_header_row(self.df_relacion)

        raw = self.df_relacion.iloc[start:].copy()
        raw.columns = raw.iloc[0]
        raw = raw.iloc[1:].reset_index(drop=True)

        raw.columns = [self._clean_col_name(c) for c in raw.columns]

        fecha_col = self._find_col(raw, ["FECHA"])
        nombre_col = self._find_col(raw, ["NOMBRES Y APELLIDOS", "PACIENTE", "NOMBRE"])
        cedula_col = self._find_col(raw, ["DOCUMENTO", "CEDULA", "IDENTIFICACION"])

        if fecha_col is None or nombre_col is None or cedula_col is None:
            self.df_relacion_parseada = pd.DataFrame(
                columns=[
                    "NOMBRE PACIENTE",
                    "IDENTIFICACION PACIENTE",
                    "FECHA_RELACION",
                ]
            )
            return

        rows = []

        for _, r in raw.iterrows():
            nombre_val = self._clean_col_name(r.get(nombre_col))
            cedula_val = self._normalize_id_value(r.get(cedula_col))
            fecha_val = pd.to_datetime(r.get(fecha_col), errors="coerce", dayfirst=True)

            if not nombre_val and not cedula_val:
                continue

            if pd.isna(fecha_val):
                continue

            rows.append(
                {
                    "NOMBRE PACIENTE": nombre_val,
                    "IDENTIFICACION PACIENTE": cedula_val,
                    "FECHA_RELACION": fecha_val.normalize(),
                }
            )

        self.df_relacion_parseada = pd.DataFrame(rows)

        if self.df_relacion_parseada.empty:
            self.df_relacion_parseada = pd.DataFrame(
                columns=[
                    "NOMBRE PACIENTE",
                    "IDENTIFICACION PACIENTE",
                    "FECHA_RELACION",
                ]
            )

    # =========================================================
    # PRE
    # =========================================================
    
    def _mark_no_vistos(self):

        if (
            self.df_sheet2 is None
            or self.df_sheet2.empty
            or self.df_relacion_parseada is None
            or self.df_relacion_parseada.empty
        ):
            return

        idc = self.colmap_main["identificacion"]
        fecha = self.colmap_main["fecha_servicio"]

        base = self.df_sheet2.copy()

        base["_id"] = base[idc].apply(
            self._normalize_id_value
        )

        base["_fecha"] = pd.to_datetime(
            base[fecha],
            errors="coerce"
        ).dt.normalize()

        rel = self.df_relacion_parseada.copy()
        rel["_id"] = rel["IDENTIFICACION PACIENTE"].apply(
            self._normalize_id_value
        )
        rel["_fecha"] = pd.to_datetime(
            rel["FECHA_RELACION"],
            errors="coerce"
        ).dt.normalize()

        matched = self._merge_relacion_base(rel, base)
        matched_source_ids = set(matched["_source_row_id"].dropna().tolist())
        self.df_sheet2["NO_VISTO"] = ~self.df_sheet2["_source_row_id"].isin(
            matched_source_ids
        )

    def _merge_relacion_base(self, rel: pd.DataFrame, base: pd.DataFrame) -> pd.DataFrame:
        """Cruza por documento/fecha y resuelve colisiones usando el nombre."""
        rel = rel.copy()
        base = base.copy()

        nombre_base = self.colmap_main["nombre"]
        rel["_nombre_rel_match"] = rel["NOMBRE PACIENTE"].apply(
            self._normalize_col_token
        )
        base["_nombre_base_match"] = base[nombre_base].apply(
            self._normalize_col_token
        )

        rel["_clave_ambigua"] = (
            rel.groupby(["_id", "_fecha"], dropna=False)["_nombre_rel_match"]
            .transform("nunique")
            .gt(1)
        )

        merged = rel.merge(base, on=["_id", "_fecha"], how="inner")
        return merged[
            ~merged["_clave_ambigua"]
            | (
                merged["_nombre_rel_match"]
                == merged["_nombre_base_match"]
            )
        ].copy()

    def build_pre(self):
        if (
            self.df_sheet2 is None
            or self.df_sheet2.empty
            or self.df_relacion_parseada is None
            or self.df_relacion_parseada.empty
        ):
            self.df_pre = pd.DataFrame(
                columns=[
                    "NOMBRE PACIENTE",
                    "IDENTIFICACION PACIENTE",
                    "No Fact",
                    "FECHA",
                    "VALOR",
                ]
            )
            total_row = pd.DataFrame(
                [["TOTAL", "", "", "", 0]], columns=self.df_pre.columns
            )
            self.df_pre = pd.concat([self.df_pre, total_row], ignore_index=True)
            return

        base = self.df_sheet2.copy()

        idc = self.colmap_main["identificacion"]
        nombre = self.colmap_main["nombre"]
        factura = self.colmap_main["factura"]
        fecha = self.colmap_main["fecha_servicio"]

        base["_id"] = base[idc].apply(self._normalize_id_value)
        base["_fecha"] = pd.to_datetime(base[fecha], errors="coerce").dt.normalize()

        rel = self.df_relacion_parseada.copy()
        rel["_id"] = rel["IDENTIFICACION PACIENTE"].apply(self._normalize_id_value)
        rel["_fecha"] = pd.to_datetime(rel["FECHA_RELACION"], errors="coerce").dt.normalize()

        merged = self._merge_relacion_base(rel, base)

        nombre_col = nombre if nombre in merged.columns else f"{nombre}_y"
        factura_col = factura if factura in merged.columns else f"{factura}_y"
        fecha_col = fecha if fecha in merged.columns else f"{fecha}_y"

        self.df_pre = pd.DataFrame(
            {
                "NOMBRE PACIENTE": merged.get(nombre_col, ""),
                "IDENTIFICACION PACIENTE": merged["_id"],
                "No Fact": merged.get(factura_col, ""),
                "FECHA": merged.get(fecha_col, ""),
                "VALOR": self.VALOR_BASE,
            }
        )

        self.df_pre = self.df_pre.sort_values(
            ["NOMBRE PACIENTE", "FECHA"]
        ).reset_index(drop=True)

        total = self.df_pre["VALOR"].sum()
        total_row = pd.DataFrame(
            [["TOTAL", "", "", "", total]], columns=self.df_pre.columns
        )

        self.df_pre = pd.concat([self.df_pre, total_row], ignore_index=True)

    # =========================================================
    # PENDIENTES
    # =========================================================

    def build_pendientes(self):
        if self.df_relacion_parseada is None or self.df_relacion_parseada.empty:
            self.df_pendientes = pd.DataFrame(
                columns=[
                    "IDENTIFICACION PACIENTE",
                    "NOMBRE PACIENTE",
                    "FECHA",
                    "OBSERVACION",
                ]
            )
            return

        pre_df = self.df_pre[self.df_pre["NOMBRE PACIENTE"] != "TOTAL"].copy()

        pre_df["_id"] = pre_df["IDENTIFICACION PACIENTE"].apply(self._normalize_id_value)
        pre_df["_fecha"] = pd.to_datetime(pre_df["FECHA"], errors="coerce").dt.normalize()

        pre_keys = set(zip(pre_df["_id"], pre_df["_fecha"]))

        rows = []

        for _, r in self.df_relacion_parseada.iterrows():
            key = (
                self._normalize_id_value(r["IDENTIFICACION PACIENTE"]),
                pd.to_datetime(r["FECHA_RELACION"], errors="coerce").normalize(),
            )

            if key not in pre_keys:
                rows.append(
                    {
                        "IDENTIFICACION PACIENTE": r["IDENTIFICACION PACIENTE"],
                        "NOMBRE PACIENTE": r["NOMBRE PACIENTE"],
                        "FECHA": pd.to_datetime(r["FECHA_RELACION"]).date(),
                        "OBSERVACION": "",
                    }
                )

        df = pd.DataFrame(rows)

        if df.empty:
            self.df_pendientes = pd.DataFrame(
                columns=[
                    "IDENTIFICACION PACIENTE",
                    "NOMBRE PACIENTE",
                    "FECHA",
                    "OBSERVACION",
                ]
            )
            return

        self.df_pendientes = df.sort_values(
            ["NOMBRE PACIENTE", "FECHA"]
        ).reset_index(drop=True)

    # =========================================================
    # OBLIGATORIO POR BASE
    # =========================================================

    def build_observacion(self):
        self.df_observacion = pd.DataFrame()

    # =========================================================
    # RESUMEN RELACION
    # =========================================================

    def _count_pendientes_days(self):
        if self.df_pendientes is None or self.df_pendientes.empty:
            return 0
        return len(self.df_pendientes)

    def _build_relacion_export_with_summary(self):
        base = self.df_relacion.copy()

        total_relacion = len(self.df_relacion_parseada)
        total_pre = len(self.df_pre) - 1 if not self.df_pre.empty else 0
        total_pendientes = self._count_pendientes_days()

        diff = total_relacion - (total_pre + total_pendientes)

        summary_rows = [
            ["", "", "", ""],
            ["RELACION MEDICO", total_relacion, "", ""],
            ["PREAUTORIZACION", total_pre, "", ""],
            ["PENDIENTES X FACT", total_pendientes, "", ""],
            ["DIF", diff, "", ""],
        ]

        summary_df = pd.DataFrame(summary_rows)
        return pd.concat([base, summary_df], ignore_index=True)

    # =========================================================
    # EXPORT
    # =========================================================

    def export(self):
        self._log("Exportando archivo...")

        relacion_export = self._build_relacion_export_with_summary()

        with pd.ExcelWriter(self.output_path, engine="openpyxl") as writer:
            self._clean(self.df_sin_nombre).to_excel(
                writer, sheet_name=self.SHEET_SIN_NOMBRE, index=False
            )
            self._clean(self.df_amarillo).to_excel(
                writer, sheet_name=self.SHEET_AMARILLO, index=False
            )
            self._clean(self.df_duplicados).to_excel(
                writer, sheet_name=self.SHEET_DUPLICADOS, index=False
            )
            self._clean(self.df_anulados).to_excel(
                writer, sheet_name=self.SHEET_ANULADOS, index=False
            )
            self._clean(self.df_sheet2).to_excel(
                writer, sheet_name=self.SHEET_DEPURADA, index=False
            )
            self._clean(self.df_pre).to_excel(
                writer, sheet_name=self.SHEET_PRE, index=False
            )
            self._clean(self.df_pendientes).to_excel(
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
                self.SHEET_DEPURADA,
                self.SHEET_PRE,
                self.SHEET_PENDIENTES,
                self.SHEET_RELACION_OUT,
            ]:
                ws = workbook[sheet_name]
                self._apply_pro_style(ws)

    # =========================================================
    # HELPERS
    # =========================================================

    def _get_working_base_excluding(self, dfs):
        work = self.df_main.copy()

        ids = set()
        for df in dfs:
            if df is not None and not df.empty and "_source_row_id" in df.columns:
                ids.update(df["_source_row_id"].tolist())

        return work[~work["_source_row_id"].isin(ids)]

    def _clean(self, df):
        if df is None or df.empty:
            return pd.DataFrame()

        return df[
            [
                c for c in df.columns
                if not str(c).startswith("_")
                and c != "NO_VISTO"
            ]
        ]

    def _find_col(self, df, options):
        for c in df.columns:
            for o in options:
                if o in str(c).upper():
                    return c
        return None

    def _find_relacion_header_row(self, df):
        for i in range(min(30, len(df))):
            row = " | ".join([str(x).upper() for x in df.iloc[i]])
            if "FECHA" in row and (
                "DOCUMENTO" in row
                or "CEDULA" in row
                or "IDENTIFICACION" in row
            ):
                return i
        return 0

    def _infer_period_from_relacion(self):
        flat_values = [str(x) for x in self.df_relacion.fillna("").values.flatten()]
        txt = " ".join(flat_values).upper()

        year = re.search(r"20\d{2}", txt)
        self.year = int(year.group()) if year else datetime.now().year
        self.month = datetime.now().month

    def _build_date_for_day(self, d):
        return pd.Timestamp(self.year, self.month, d)

    def _auto_adjust_columns(self, worksheet):
        for col in worksheet.columns:
            max_length = 0
            col_letter = col[0].column_letter

            for cell in col:
                try:
                    if cell.value is not None:
                        max_length = max(max_length, len(str(cell.value)))
                except Exception:
                    pass

            adjusted_width = min(max_length + 3, 45)
            worksheet.column_dimensions[col_letter].width = adjusted_width

    def _apply_pro_style(self, worksheet):
        from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
        

        self._auto_adjust_columns(worksheet)

        header_fill = PatternFill("solid", fgColor="D9EAF7")
        total_fill = PatternFill("solid", fgColor="FFF2CC")
        thin = Side(style="thin", color="B7C9D6")

        worksheet.freeze_panes = "A2"

        if worksheet.max_row >= 1 and worksheet.title != self.SHEET_RELACION_OUT:
            worksheet.auto_filter.ref = worksheet.dimensions

        for row in worksheet.iter_rows():
            for cell in row:
                cell.alignment = Alignment(
                    vertical="top",
                    horizontal="left",
                    wrap_text=True,
                )
                cell.border = Border(
                    left=thin, right=thin, top=thin, bottom=thin
                )

        if worksheet.title != self.SHEET_RELACION_OUT and worksheet.max_row >= 1:
            for cell in worksheet[1]:
                cell.font = Font(bold=True)
                cell.fill = header_fill

        if worksheet.title == self.SHEET_PRE:
            for row in range(2, worksheet.max_row + 1):
                if worksheet.cell(row=row, column=1).value == "TOTAL":
                    for cell in worksheet[row]:
                        cell.font = Font(bold=True)
                        cell.fill = total_fill
                        
        if worksheet.title == self.SHEET_DEPURADA:

            yellow_fill = PatternFill(
                "solid",
                fgColor="FFFF00"
            )

            if (
                hasattr(self, "df_sheet2")
                and "NO_VISTO" in self.df_sheet2.columns
            ):

                for idx, flag in enumerate(
                    self.df_sheet2["NO_VISTO"],
                    start=2
                ):

                    if flag:

                        for cell in worksheet[idx]:
                            cell.fill = yellow_fill                

        if worksheet.title == self.SHEET_PENDIENTES:
            for row in range(2, worksheet.max_row + 1):
                worksheet.row_dimensions[row].height = 22

    # =========================================================
    # COLUMNAS / NORMALIZACION
    # =========================================================

    def _resolve_main_columns(self, columns):
        aliases = {
            "tip_id": [
                "TIP.ID. PACIENTE",
                "TIP ID PACIENTE",
                "TIPO ID PACIENTE",
            ],
            "identificacion": [
                "IDENTIFICACION PACIENTE",
                "IDENTIFICACIÓN PACIENTE",
                "CEDULA PACIENTE",
                "CÉDULA PACIENTE",
                "DOCUMENTO PACIENTE",
            ],
            "nombre": [
                "NOMBRE PACIENTE",
                "PACIENTE",
                "NOMBRES Y APELLIDOS",
            ],
            "factura": [
                "No FAC",
                "NO FAC",
                "FACTURA",
                "NRO FACTURA",
                "NUMERO FACTURA",
            ],
            "fecha_servicio": [
                "FECHA SERVICIO",
                "FECHA DEL SERVICIO",
                "F. SERVICIO",
                "FECHA",
            ],
            "codigo_procedimiento": [
                "CODIGO PROCEDIMIENTO",
                "CÓDIGO PROCEDIMIENTO",
                "CODIGO",
                "CUPS",
            ],
            "procedimiento": [
                "PROCEDIMIENTO",
                "DESCRIPCION PROCEDIMIENTO",
                "DESCRIPCIÓN PROCEDIMIENTO",
                "SERVICIO",
            ],
            "saldo": [
                "SALDO",
                "VALOR SALDO",
                "VR SALDO",
                "VALOR",
            ],
            "contrato": [
                "CONTRATO",
            ],
        }

        resolved = {}
        for key, alias_list in aliases.items():
            col = self._find_matching_column(columns, alias_list)
            if key == "contrato":
                resolved[key] = col
                continue
            if not col:
                raise ValueError(
                    f"No se pudo identificar la columna requerida '{key}' "
                    f"en la hoja principal. Columnas detectadas: {columns}"
                )
            resolved[key] = col

        return resolved

    def _find_matching_column(self, columns, aliases):
        normalized_columns = {self._normalize_col_token(c): c for c in columns}
        for alias in aliases:
            norm = self._normalize_col_token(alias)
            if norm in normalized_columns:
                return normalized_columns[norm]
        return None

    def _clean_col_name(self, value):
        if pd.isna(value):
            return ""
        return str(value).strip()

    def _normalize_col_token(self, text):
        txt = self._safe_str(text).upper()
        txt = (
            txt.replace("Á", "A")
            .replace("É", "E")
            .replace("Í", "I")
            .replace("Ó", "O")
            .replace("Ú", "U")
            .replace(".", "")
            .replace("(", "")
            .replace(")", "")
        )
        txt = re.sub(r"\s+", " ", txt).strip()
        return txt

    def _normalize_id_value(self, value):
        txt = self._clean_col_name(value)
        if not txt:
            return ""
        if txt.endswith(".0"):
            txt = txt[:-2]
        txt = re.sub(r"[^0-9A-Za-z]", "", txt)
        return txt.strip()
