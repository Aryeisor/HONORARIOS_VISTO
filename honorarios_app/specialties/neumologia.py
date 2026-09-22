# honorarios_app/specialties/neumologia.py

import re
from calendar import monthrange
from datetime import datetime

import pandas as pd

from openpyxl.styles import Alignment, Font, PatternFill, Border, Side

from honorarios_app.specialties.base_vistos import BaseVistos


class NeumologiaVistos(BaseVistos):
    SHEET_RELACION = "RELACION MEDICO"
    SHEET_SIN_NOMBRE = "SIN NOMBRE"
    SHEET_DUPLICADOS = "DUPLICADOS"
    SHEET_ANULADOS = "ANULADOS"
    SHEET_DEPURADA = "sheet(2)"
    SHEET_PRE = "PRE"
    SHEET_PENDIENTES = "PENDIENTES X FACT"
    SHEET_OBSERVACION = "OBSERVACION"

    VALOR_BASE = 44000

    def __init__(self, input_path, output_path, progress_cb=None):
        super().__init__(input_path, output_path, progress_cb)

        self.sheet_main_name = None
        self.relacion_rows = []
        self.df_relacion_resumen = None

        self.month = None
        self.year = None
        self.days_in_month = 31

        self.colmap_main = {}
        self.colmap_rel = {}

    # =========================================================
    # FLUJO
    # =========================================================

    def process(self):
        self._log("Iniciando procesamiento...")

        self.load_data()

        self.process_sin_nombre()
        self.process_anulados()
        self.process_duplicados()

        self.build_sheet2()
        self.parse_relacion_medico()
        self._marcar_no_vistos_sheet2()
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

        if self.SHEET_RELACION not in sheet_names:
            raise ValueError(
                f"No se encontró la hoja obligatoria '{self.SHEET_RELACION}'."
            )

        self.sheet_main_name = self._find_main_sheet(sheet_names)
        if not self.sheet_main_name:
            raise ValueError(
                "No se encontró la hoja principal de Hosvital. "
                "Debe existir una hoja distinta de RELACION MEDICO."
            )

        self.df_relacion = pd.read_excel(
            self.input_path,
            sheet_name=self.SHEET_RELACION,
            header=None,
        )

        df_main_raw = pd.read_excel(
            self.input_path,
            sheet_name=self.sheet_main_name,
            header=None,
        )

        main_header_idx = self._find_main_header_row(df_main_raw)
        if main_header_idx is None:
            raise ValueError(
                "No se pudo identificar el encabezado real de la hoja principal de Hosvital."
            )

        self.df_main = pd.read_excel(
            self.input_path,
            sheet_name=self.sheet_main_name,
            header=main_header_idx,
        )

        self.df_main.columns = [self._clean_col_name(c) for c in self.df_main.columns]
        self.df_main["_source_row_id"] = range(len(self.df_main))

        self.colmap_main = self._resolve_main_columns(self.df_main.columns.tolist())
        self._infer_period_from_relacion()

        self._log(
            f"Hoja principal detectada: {self.sheet_main_name} | "
            f"Fila encabezado principal: {main_header_idx} | "
            f"Hoja relación: {self.SHEET_RELACION}"
        )

    def _find_main_sheet(self, sheet_names):
        candidates = [s for s in sheet_names if s.strip().upper() != self.SHEET_RELACION]
        return candidates[0] if candidates else None

    def _find_main_header_row(self, df):
        for idx in range(min(len(df), 40)):
            row_vals = [self._clean_col_name(v).upper() for v in df.iloc[idx].tolist()]
            row_str = " | ".join(row_vals)

            has_tip = "TIP.ID. PACIENTE" in row_str or "TIP ID PACIENTE" in row_str
            has_id = "IDENTIFICACION PACIENTE" in row_str or "IDENTIFICACIÓN PACIENTE" in row_str
            has_nombre = "NOMBRE PACIENTE" in row_str
            has_fact = "NO FAC" in row_str or "FACTURA" in row_str

            if (has_tip and has_id) or (has_id and has_nombre and has_fact):
                return idx

        return None

    # =========================================================
    # EXCLUSIONES
    # =========================================================

    def process_sin_nombre(self):
        self._log("Construyendo hoja SIN NOMBRE...")

        tip_id = self.colmap_main["tip_id"]
        identificacion = self.colmap_main["identificacion"]
        nombre = self.colmap_main["nombre"]

        mask = (
            self.df_main[tip_id].isna() | (self.df_main[tip_id].astype(str).str.strip() == "")
        ) | (
            self.df_main[identificacion].isna() | (self.df_main[identificacion].astype(str).str.strip() == "")
        ) | (
            self.df_main[nombre].isna() | (self.df_main[nombre].astype(str).str.strip() == "")
        )

        self.df_sin_nombre = self.df_main.loc[mask].copy()

    def process_anulados(self):
        self._log("Construyendo hoja ANULADOS...")

        base = self._get_working_base_excluding([self.df_sin_nombre]).copy()

        if base.empty:
            self.df_anulados = pd.DataFrame(columns=self.df_main.columns)
            return

        fac_col = self.colmap_main["factura"]
        id_col = self.colmap_main["identificacion"]
        proc_col = self.colmap_main["codigo_procedimiento"]
        fecha_col = self.colmap_main["fecha_servicio"]
        saldo_col = self.colmap_main["saldo"]

        tmp = base.copy()
        tmp["_grp_fac"] = tmp[fac_col].apply(self._safe_str)
        tmp["_grp_id"] = tmp[id_col].apply(self._normalize_id)
        tmp["_grp_proc"] = tmp[proc_col].apply(self._safe_str)
        tmp["_grp_fecha"] = pd.to_datetime(tmp[fecha_col], errors="coerce").dt.normalize()
        tmp["_grp_saldo"] = pd.to_numeric(tmp[saldo_col], errors="coerce").fillna(0)

        group_cols = ["_grp_fac", "_grp_id", "_grp_proc", "_grp_fecha"]

        grp = tmp.groupby(group_cols, dropna=False)["_grp_saldo"].agg(
            total="sum",
            min_val="min",
            max_val="max",
            count="count",
        ).reset_index()

        grp_ok = grp[
            (grp["total"].round(2) == 0)
            & (grp["min_val"] < 0)
            & (grp["max_val"] > 0)
        ].copy()

        if grp_ok.empty:
            self.df_anulados = pd.DataFrame(columns=self.df_main.columns)
            return

        anulados = tmp.merge(
            grp_ok[group_cols],
            on=group_cols,
            how="inner",
        )

        self.df_anulados = anulados.drop(
            columns=["_grp_fac", "_grp_id", "_grp_proc", "_grp_fecha", "_grp_saldo"],
            errors="ignore",
        )

    def process_duplicados(self):
        self._log("Construyendo hoja DUPLICADOS...")

        base = self._get_working_base_excluding(
            [self.df_sin_nombre, self.df_anulados]
        ).copy()

        if base.empty:
            self.df_duplicados = pd.DataFrame(columns=self.df_main.columns)
            return

        fac_col = self.colmap_main["factura"]
        id_col = self.colmap_main["identificacion"]
        proc_col = self.colmap_main["codigo_procedimiento"]
        fecha_col = self.colmap_main["fecha_servicio"]

        tmp = base.copy()
        tmp["_dup_fac"] = tmp[fac_col].apply(self._safe_str)
        tmp["_dup_id"] = tmp[id_col].apply(self._normalize_id)
        tmp["_dup_proc"] = tmp[proc_col].apply(self._safe_str)
        tmp["_dup_fecha"] = pd.to_datetime(tmp[fecha_col], errors="coerce").dt.normalize()

        dup_same_proc = tmp.duplicated(
            subset=["_dup_fac", "_dup_id", "_dup_proc", "_dup_fecha"],
            keep="first",
        )

        tmp_step = tmp.loc[~dup_same_proc].copy()

        dup_same_day = tmp_step.duplicated(
            subset=["_dup_id", "_dup_fecha"],
            keep="first",
        )

        duplicados_exactos = tmp.loc[dup_same_proc].copy()
        duplicados_por_dia = tmp_step.loc[dup_same_day].copy()

        self.df_duplicados = pd.concat(
            [duplicados_exactos, duplicados_por_dia],
            ignore_index=True,
        )

        self.df_duplicados = self.df_duplicados.drop(
            columns=["_dup_fac", "_dup_id", "_dup_proc", "_dup_fecha"],
            errors="ignore",
        )

    def build_sheet2(self):
        self._log("Construyendo hoja sheet(2)...")

        self.df_sheet2 = self._get_working_base_excluding(
            [self.df_sin_nombre, self.df_duplicados, self.df_anulados]
        ).copy()

        # Marcar pacientes facturados que no fueron vistos
        self._marcar_no_vistos_sheet2()
        
    def _marcar_no_vistos_sheet2(self):
        """
        Marca los registros facturados que no aparecen
        en la Relación Médica para resaltarlos en amarillo.
        """

        if self.df_sheet2.empty:
            return

        # Si todavía no existe la relación médica
        # simplemente se crea la columna.
        if not hasattr(self, "df_relacion_parseada"):
            self.df_sheet2["_NO_VISTO"] = False
            return

        if self.df_relacion_parseada.empty:
            self.df_sheet2["_NO_VISTO"] = False
            return

        id_col = self.colmap_main["identificacion"]
        fecha_col = self.colmap_main["fecha_servicio"]

        base = self.df_sheet2.copy()

        base["_ID"] = base[id_col].apply(self._normalize_id)

        base["_FECHA"] = (
            pd.to_datetime(
                base[fecha_col],
                errors="coerce"
            )
            .dt.normalize()
        )

        relacion = self.df_relacion_parseada.copy()

        relacion["_ID"] = (
            relacion["IDENTIFICACION PACIENTE"]
            .apply(self._normalize_id)
        )

        relacion["_FECHA"] = (
            pd.to_datetime(
                relacion["FECHA_RELACION"],
                errors="coerce"
            )
            .dt.normalize()
        )

        llaves_relacion = set(
            zip(
                relacion["_ID"],
                relacion["_FECHA"]
            )
        )

        self.df_sheet2["_NO_VISTO"] = ~base.apply(
            lambda r: (
                r["_ID"],
                r["_FECHA"]
            ) in llaves_relacion,
            axis=1
        )    

    # =========================================================
    # RELACION MEDICO
    # =========================================================

    def parse_relacion_medico(self):
        self._log("Interpretando hoja RELACION MEDICO...")

        start_idx = self._find_relacion_header_row(self.df_relacion)
        if start_idx is None:
            raise ValueError(
                "No se pudo identificar el encabezado de la hoja RELACION MEDICO."
            )

        raw = self.df_relacion.iloc[start_idx:].copy()
        raw.columns = raw.iloc[0].tolist()
        raw = raw.iloc[1:].reset_index(drop=True)
        raw.columns = [self._clean_col_name(c) for c in raw.columns]

        self.colmap_rel = self._resolve_relacion_columns(raw.columns.tolist())

        nombre_col = self.colmap_rel["nombre"]
        cedula_col = self.colmap_rel["cedula"]
        factura_col = self.colmap_rel.get("factura")
        servicio_col = self.colmap_rel.get("servicio")

        day_columns = self._find_day_columns(raw.columns.tolist())
        if not day_columns:
            raise ValueError(
                "No se identificaron columnas de días (1..31) en RELACION MEDICO."
            )

        rows = []

        for _, row in raw.iterrows():
            nombre = self._safe_str(row.get(nombre_col))
            cedula = self._normalize_id(row.get(cedula_col))

            if not nombre and not cedula:
                continue

            factura = self._safe_str(row.get(factura_col)) if factura_col else ""
            servicio = self._safe_str(row.get(servicio_col)) if servicio_col else ""

            visited_days = []
            for day_col in day_columns:
                val = self._safe_str(row.get(day_col)).upper()
                if val == "X":
                    day_num = self._extract_day_number(day_col)
                    if day_num:
                        visited_days.append(day_num)

            if not visited_days:
                continue

            for day in visited_days:
                visit_date = self._build_date_for_day(day)
                rows.append(
                    {
                        "NOMBRE PACIENTE": nombre,
                        "IDENTIFICACION PACIENTE": cedula,
                        "No Fact": factura,
                        "SERVICIO": servicio,
                        "DIA_RELACION": day,
                        "FECHA_RELACION": visit_date,
                    }
                )

        self.relacion_rows = rows

        self.df_relacion_parseada = pd.DataFrame(rows)
        if self.df_relacion_parseada.empty:
            self.df_relacion_parseada = pd.DataFrame(
                columns=[
                    "NOMBRE PACIENTE",
                    "IDENTIFICACION PACIENTE",
                    "No Fact",
                    "SERVICIO",
                    "DIA_RELACION",
                    "FECHA_RELACION",
                ]
            )

    # =========================================================
    # PRE / PENDIENTES / OBSERVACION
    # =========================================================

    def build_pre(self):
        self._log("Construyendo hoja PRE...")

        if self.df_sheet2.empty or self.df_relacion_parseada.empty:
            self.df_pre = pd.DataFrame(
                columns=[
                    "NOMBRE PACIENTE",
                    "IDENTIFICACION PACIENTE",
                    "No Fact",
                    "FECHA",
                    "VALOR",
                ]
            )
            self.df_pre_match = self.df_pre.copy()
            return

        id_col = self.colmap_main["identificacion"]
        nombre_col = self.colmap_main["nombre"]
        factura_col = self.colmap_main["factura"]
        fecha_col = self.colmap_main["fecha_servicio"]

        base = self.df_sheet2.copy()
        base["_id_norm"] = base[id_col].apply(self._normalize_id)
        base["_fecha_norm"] = pd.to_datetime(base[fecha_col], errors="coerce").dt.normalize()

        base = base.rename(
            columns={
                nombre_col: "_BASE_NOMBRE_PACIENTE",
                factura_col: "_BASE_NO_FACT",
                fecha_col: "_BASE_FECHA",
            }
        )

        rel = self.df_relacion_parseada.copy()
        rel["_id_norm"] = rel["IDENTIFICACION PACIENTE"].apply(self._normalize_id)
        rel["_fecha_norm"] = pd.to_datetime(rel["FECHA_RELACION"], errors="coerce").dt.normalize()

        base["_base_index"] = range(len(base))
        rel["_rel_index"] = range(len(rel))

        merged = rel.merge(
            base[
                [
                    "_base_index",
                    "_id_norm",
                    "_fecha_norm",
                    "_BASE_NOMBRE_PACIENTE",
                    "_BASE_NO_FACT",
                    "_BASE_FECHA",
                ]
            ],
            on=["_id_norm", "_fecha_norm"],
            how="left",
        )

        matched = merged[merged["_base_index"].notna()].copy()
        self.df_pre_match = matched.copy()

        if matched.empty:
            self.df_pre = pd.DataFrame(
                columns=[
                    "NOMBRE PACIENTE",
                    "IDENTIFICACION PACIENTE",
                    "No Fact",
                    "FECHA",
                    "VALOR",
                ]
            )
            return

        self.df_pre = pd.DataFrame(
            {
                "NOMBRE PACIENTE": matched["_BASE_NOMBRE_PACIENTE"].fillna(matched["NOMBRE PACIENTE"]),
                "IDENTIFICACION PACIENTE": matched["_id_norm"],
                "No Fact": matched["_BASE_NO_FACT"],
                "FECHA": pd.to_datetime(matched["_BASE_FECHA"], errors="coerce").dt.date,
                "VALOR": self.VALOR_BASE,
            }
        )

        if not self.df_pre.empty:
            self.df_pre = self.df_pre.sort_values(
                by=["NOMBRE PACIENTE", "FECHA"],
                na_position="last"
            ).reset_index(drop=True)

    def build_pendientes(self):
        self._log("Construyendo hoja PENDIENTES X FACT...")

        if self.df_relacion_parseada.empty:
            self.df_pendientes = pd.DataFrame(
                columns=[
                    "NOMBRE PACIENTE",
                    "IDENTIFICACION PACIENTE",
                    "FECHA VISITA MEDICO",
                    "OBSERVACION",
                ]
            )
            return

        matched_keys = set()
        if hasattr(self, "df_pre_match") and not self.df_pre_match.empty:
            for _, row in self.df_pre_match.iterrows():
                fecha_norm = pd.to_datetime(row["_fecha_norm"], errors="coerce")
                if pd.notna(fecha_norm):
                    fecha_norm = fecha_norm.normalize()

                matched_keys.add(
                    (
                        self._normalize_id(row["_id_norm"]),
                        fecha_norm,
                    )
                )

        rows = []
        grouped = self.df_relacion_parseada.groupby(
            ["NOMBRE PACIENTE", "IDENTIFICACION PACIENTE"], dropna=False
        )

        for (nombre, identificacion), grp in grouped:
            patient_matches = 0
            patient_dates = []

            for _, row in grp.iterrows():
                fecha_rel = pd.to_datetime(row["FECHA_RELACION"], errors="coerce")
                if pd.notna(fecha_rel):
                    fecha_rel = fecha_rel.normalize()

                patient_dates.append(fecha_rel)

                key = (
                    self._normalize_id(row["IDENTIFICACION PACIENTE"]),
                    fecha_rel,
                )
                if key in matched_keys:
                    patient_matches += 1

            if patient_matches == 0:
                for fecha_rel in sorted([f for f in patient_dates if pd.notna(f)]):
                    rows.append(
                        {
                            "NOMBRE PACIENTE": nombre,
                            "IDENTIFICACION PACIENTE": identificacion,
                            "FECHA VISITA MEDICO": fecha_rel.date(),
                            "OBSERVACION": "",
                        }
                    )

        self.df_pendientes = pd.DataFrame(rows)
        if self.df_pendientes.empty:
            self.df_pendientes = pd.DataFrame(
                columns=[
                    "NOMBRE PACIENTE",
                    "IDENTIFICACION PACIENTE",
                    "FECHA VISITA MEDICO",
                    "OBSERVACION",
                ]
            )
        else:
            self.df_pendientes = self.df_pendientes.sort_values(
                ["NOMBRE PACIENTE", "FECHA VISITA MEDICO"]
            ).reset_index(drop=True)

    def build_observacion(self):
        self._log("Construyendo hoja OBSERVACION...")

        if self.df_relacion_parseada.empty:
            self.df_observacion = pd.DataFrame(
                columns=[
                    "NOMBRE PACIENTE",
                    "IDENTIFICACION PACIENTE",
                    "CUANTOS DIAS TIENE EL MEDICO",
                    "CUANTOS DIAS APARECE EN LA PRE",
                    "DIFERENCIA DE DIAS",
                    "FECHA FALTANTE",
                    "OBSERVACION",
                ]
            )
            return

        rel = self.df_relacion_parseada.copy()
        rel["FECHA_RELACION"] = pd.to_datetime(
            rel["FECHA_RELACION"], errors="coerce"
        ).dt.normalize()
        rel["_id_norm"] = rel["IDENTIFICACION PACIENTE"].apply(self._normalize_id)

        pre = self.df_pre.copy()
        if not pre.empty:
            pre["FECHA"] = pd.to_datetime(pre["FECHA"], errors="coerce").dt.normalize()
            pre["_id_norm"] = pre["IDENTIFICACION PACIENTE"].apply(self._normalize_id)

        rel_group = rel.groupby("_id_norm", dropna=False).agg(
            NOMBRE_PACIENTE=("NOMBRE PACIENTE", "first"),
            REL_FECHAS=("FECHA_RELACION", list),
        ).reset_index()

        if pre.empty:
            pre_group = pd.DataFrame(
                columns=[
                    "_id_norm",
                    "PRE_FECHAS",
                ]
            )
        else:
            pre_group = pre.groupby("_id_norm", dropna=False)["FECHA"].apply(list).reset_index(name="PRE_FECHAS")

        merged = rel_group.merge(
            pre_group,
            on="_id_norm",
            how="left",
        )

        rows = []
        for _, row in merged.iterrows():
            rel_dates = [d for d in row["REL_FECHAS"] if pd.notna(d)]
            pre_dates = row["PRE_FECHAS"] if isinstance(row["PRE_FECHAS"], list) else []
            pre_dates = [d for d in pre_dates if pd.notna(d)]

            rel_set = sorted(set(rel_dates))
            pre_set = sorted(set(pre_dates))

            if len(pre_set) == 0:
                continue

            faltantes = [d for d in rel_set if d not in pre_set]
            if not faltantes:
                continue

            for fecha_faltante in faltantes:
                rows.append(
                    {
                        "NOMBRE PACIENTE": row["NOMBRE_PACIENTE"],
                        "IDENTIFICACION PACIENTE": row["_id_norm"],
                        "CUANTOS DIAS TIENE EL MEDICO": len(rel_dates),
                        "CUANTOS DIAS APARECE EN LA PRE": len(pre_dates),
                        "DIFERENCIA DE DIAS": len(faltantes),
                        "FECHA FALTANTE": fecha_faltante.date() if pd.notna(fecha_faltante) else "",
                        "OBSERVACION": "",
                    }
                )

        self.df_observacion = pd.DataFrame(rows)
        if self.df_observacion.empty:
            self.df_observacion = pd.DataFrame(
                columns=[
                    "NOMBRE PACIENTE",
                    "IDENTIFICACION PACIENTE",
                    "CUANTOS DIAS TIENE EL MEDICO",
                    "CUANTOS DIAS APARECE EN LA PRE",
                    "DIFERENCIA DE DIAS",
                    "FECHA FALTANTE",
                    "OBSERVACION",
                ]
            )
        else:
            self.df_observacion = self.df_observacion.sort_values(
                ["NOMBRE PACIENTE", "FECHA FALTANTE"]
            ).reset_index(drop=True)

    # =========================================================
    # EXPORTACION
    # =========================================================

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

            pre_export = self._build_pre_export()
            pre_export.to_excel(
                writer, sheet_name=self.SHEET_PRE, index=False
            )

            self._prepare_output_df(self.df_pendientes).to_excel(
                writer, sheet_name=self.SHEET_PENDIENTES, index=False
            )
            self._prepare_output_df(self.df_observacion).to_excel(
                writer, sheet_name=self.SHEET_OBSERVACION, index=False
            )
            relacion_export.to_excel(
                writer, sheet_name=self.SHEET_RELACION, index=False, header=False
            )

            workbook = writer.book

            for sheet_name in [
                self.SHEET_PRE,
                self.SHEET_PENDIENTES,
                self.SHEET_OBSERVACION,
            ]:
                ws = workbook[sheet_name]
                self._apply_pro_style(ws)
                
            ws_sheet2 = workbook[self.SHEET_DEPURADA]

            amarillo = PatternFill(
                fill_type="solid",
                fgColor="FFFF00"
            )

            if "_NO_VISTO" in self.df_sheet2.columns:

                for idx, marcado in enumerate(
                    self.df_sheet2["_NO_VISTO"],
                    start=2
                ):

                    if bool(marcado):

                        for celda in ws_sheet2[idx]:
                            celda.fill = amarillo   

    # =========================================================
    # RESUMEN RELACION
    # =========================================================

    def _build_relacion_export_with_summary(self):
        base = self.df_relacion.copy()

        total_relacion = len(self.df_relacion_parseada)
        total_pre = len(self.df_pre)
        total_pendientes = self._count_pendientes_days()
        total_observacion = self._count_observacion_days()

        diff = total_relacion - (total_pre + total_pendientes + total_observacion)

        summary_rows = [
            ["", "", "", ""],
            ["RELACION MEDICO", total_relacion, "", ""],
            ["PREAUTORIZACION", total_pre, "", ""],
            ["PENDIENTES X FACT", total_pendientes, "", ""],
            ["OBSERVACION", total_observacion, "", ""],
            ["DIF", diff, "", ""],
        ]

        summary_df = pd.DataFrame(summary_rows)
        return pd.concat([base, summary_df], ignore_index=True)

    def _count_pendientes_days(self):
        if self.df_pendientes is None or self.df_pendientes.empty:
            return 0
        return len(self.df_pendientes)

    def _count_observacion_days(self):
        if self.df_observacion is None or self.df_observacion.empty:
            return 0
        return len(self.df_observacion)

    # =========================================================
    # HELPERS DE NEGOCIO
    # =========================================================

    def _get_working_base_excluding(self, dfs_to_exclude):
        work = self.df_main.copy()

        exclude_ids = set()
        for df in dfs_to_exclude:
            if df is None or df.empty:
                continue

            if "_source_row_id" in df.columns:
                exclude_ids.update(df["_source_row_id"].dropna().tolist())
            else:
                exclude_ids.update(df.index.tolist())

        if "_source_row_id" in work.columns:
            filtered = work.loc[~work["_source_row_id"].isin(exclude_ids)].copy()
        else:
            filtered = work.loc[~work.index.isin(exclude_ids)].copy()

        return filtered

    def _prepare_output_df(self, df):
        if df is None or df.empty:
            return pd.DataFrame()
        cols = [
            c
            for c in df.columns
            if c != "_NO_VISTO"
            and not str(c).startswith("_")
        ]
        return df[cols].copy()

    def _build_pre_export(self):
        base_cols = [
            "NOMBRE PACIENTE",
            "IDENTIFICACION PACIENTE",
            "No Fact",
            "FECHA",
            "VALOR",
        ]

        if self.df_pre is None or self.df_pre.empty:
            pre_export = pd.DataFrame(columns=base_cols)
        else:
            pre_export = self.df_pre.copy()
            pre_export = pre_export.sort_values(
                by=["NOMBRE PACIENTE", "FECHA"],
                na_position="last"
            ).reset_index(drop=True)

        total_valor = pd.to_numeric(pre_export["VALOR"], errors="coerce").fillna(0).sum() if not pre_export.empty else 0

        total_row = {
            "NOMBRE PACIENTE": "",
            "IDENTIFICACION PACIENTE": "",
            "No Fact": "",
            "FECHA": "TOTAL",
            "VALOR": total_valor,
        }

        pre_export = pd.concat(
            [pre_export, pd.DataFrame([total_row])],
            ignore_index=True,
        )

        return pre_export

    def _infer_period_from_relacion(self):
        sample_texts = self.df_relacion.astype(str).fillna("").agg(" ".join, axis=1).tolist()
        joined = " ".join(sample_texts).upper()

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
            (r"\bOCTUBRE\b", 10),
            (r"\bNOVIEMBRE\b", 11),
            (r"\bDICIEMBRE\b", 12),
        ]

        found_month = None
        for pattern, month_num in month_patterns:
            if re.search(pattern, joined):
                found_month = month_num
                break

        if found_month is None:
            short_patterns = [
                (r"\bENE\b", 1),
                (r"\bFEB\b", 2),
                (r"\bMAR\b", 3),
                (r"\bABR\b", 4),
                (r"\bMAY\b", 5),
                (r"\bJUN\b", 6),
                (r"\bJUL\b", 7),
                (r"\bAGO\b", 8),
                (r"\bSEP\b", 9),
                (r"\bSEPT\b", 9),
                (r"\bOCT\b", 10),
                (r"\bNOV\b", 11),
                (r"\bDIC\b", 12),
            ]
            for pattern, month_num in short_patterns:
                if re.search(pattern, joined):
                    found_month = month_num
                    break

        year_match = re.search(r"\b(20\d{2})\b", joined)
        found_year = int(year_match.group(1)) if year_match else datetime.now().year

        self.month = found_month or datetime.now().month
        self.year = found_year
        self.days_in_month = monthrange(self.year, self.month)[1]

    def _find_relacion_header_row(self, df):
        for idx in range(min(len(df), 30)):
            row_vals = [self._clean_col_name(v) for v in df.iloc[idx].tolist()]
            row_str = " | ".join(row_vals).upper()
            if "PACIENTE" in row_str and ("CEDULA" in row_str or "CÉDULA" in row_str):
                return idx
        return None

    def _find_day_columns(self, columns):
        day_cols = []
        for col in columns:
            day_num = self._extract_day_number(col)
            if day_num and 1 <= day_num <= 31:
                day_cols.append(col)
        return day_cols

    def _extract_day_number(self, col_name):
        txt = self._safe_str(col_name)
        if txt.isdigit():
            return int(txt)
        m = re.match(r"^(\d{1,2})$", txt)
        if m:
            return int(m.group(1))
        return None

    def _build_date_for_day(self, day):
        if not self.month or not self.year:
            return pd.NaT
        try:
            return pd.Timestamp(year=self.year, month=self.month, day=int(day)).normalize()
        except Exception:
            return pd.NaT

    def _join_dates(self, values):
        formatted = []
        for v in values:
            dt = pd.to_datetime(v, errors="coerce")
            if pd.notna(dt):
                formatted.append(dt.strftime("%Y-%m-%d"))
            else:
                s = self._safe_str(v)
                if s:
                    formatted.append(s)
        return ", ".join(formatted)

    # =========================================================
    # ESTILO PRO
    # =========================================================

    def _apply_pro_style(self, worksheet):
        header_fill = PatternFill("solid", fgColor="D9EAF7")
        total_fill = PatternFill("solid", fgColor="FFF2CC")
        thin = Side(style="thin", color="B7C9D6")

        worksheet.freeze_panes = "A2"

        if worksheet.max_row >= 1:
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

        if worksheet.max_row >= 1:
            for cell in worksheet[1]:
                cell.font = Font(bold=True)
                cell.fill = header_fill

        if worksheet.title == self.SHEET_PRE:
            for row in range(2, worksheet.max_row + 1):
                valor_col_fecha = worksheet.cell(row=row, column=4).value
                if valor_col_fecha == "TOTAL":
                    for cell in worksheet[row]:
                        cell.font = Font(bold=True)
                        cell.fill = total_fill

        if worksheet.title in [self.SHEET_PENDIENTES, self.SHEET_OBSERVACION]:
            for row in range(2, worksheet.max_row + 1):
                worksheet.row_dimensions[row].height = 24

        self._auto_adjust_columns(worksheet)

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

    # =========================================================
    # RESOLUCION DE COLUMNAS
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
        }

        resolved = {}
        for key, alias_list in aliases.items():
            col = self._find_matching_column(columns, alias_list)
            if not col:
                raise ValueError(
                    f"No se pudo identificar la columna requerida '{key}' "
                    f"en la hoja principal. Columnas detectadas: {columns}"
                )
            resolved[key] = col

        return resolved

    def _resolve_relacion_columns(self, columns):
        aliases = {
            "nombre": [
                "PACIENTE",
                "NOMBRE PACIENTE",
                "NOMBRES Y APELLIDOS",
            ],
            "cedula": [
                "CEDULA",
                "CÉDULA",
                "IDENTIFICACION PACIENTE",
                "IDENTIFICACIÓN PACIENTE",
                "IDENTIFICACION",
            ],
            "factura": [
                "FACTURA",
                "NO FACT",
                "No Fact",
            ],
            "servicio": [
                "SERVICIO",
                "PROCEDIMIENTO",
            ],
        }

        resolved = {}
        for key in ["nombre", "cedula"]:
            col = self._find_matching_column(columns, aliases[key])
            if not col:
                raise ValueError(
                    f"No se pudo identificar la columna '{key}' en RELACION MEDICO."
                )
            resolved[key] = col

        for key in ["factura", "servicio"]:
            resolved[key] = self._find_matching_column(columns, aliases[key])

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