from pathlib import Path
import os
import re
from datetime import datetime, timedelta

import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from honorarios_app.specialties.base_vistos import BaseVistos


class NeurocirugiaVistos(BaseVistos):
    OUT_SHEET2 = "sheet(2)"
    OUT_DUPLICADOS = "DUPLICADOS"
    OUT_ANULADOS = "ANULADOS"
    OUT_PRE_CIRUGIA = "PRE CIRUGIA"
    OUT_CIRUGIA = "CIRUGIA"
    OUT_PRE_INTER = "PRE INTERCONSULTAS"
    OUT_INTER = "INTERCONSULTAS Y EVOLUCIONES"
    OUT_PRE_CONSULTA = "PRE CONSULTA"
    OUT_CONSULTA = "CONSULTA EXTERNA"
    OUT_PEND = "PENDIENTES X FACT"

    SHEET_MAIN_CANDIDATES = ["SHEET0", "SHEET(0)"]
    SHEET_REL_CIR = "CIRUGIA"
    SHEET_REL_INTER = "INTERCONSULTAS Y EVOLUCIONES"
    SHEET_REL_CONSULTA = "CONSULTA EXTERNA"
    SHEET_HOSVI = "HOSVIREPORT"

    def __init__(self, input_path, output_path, progress_cb=None):
        super().__init__(input_path, output_path, progress_cb)
        self.sheet_main_name = None
        self.sheet_rel_cir_name = None
        self.sheet_rel_inter_name = None
        self.sheet_rel_consulta_name = None
        self.sheet_hosvi_name = None
        self.colmap_main = {}

        self.df_main = pd.DataFrame()
        self.df_sin_nombre = pd.DataFrame()
        self.df_anulados = pd.DataFrame()
        self.df_duplicados = pd.DataFrame()
        self.df_sheet2 = pd.DataFrame()

        self.df_rel_cirugia = pd.DataFrame()
        self.df_rel_inter = pd.DataFrame()
        self.df_rel_consulta = pd.DataFrame()
        self.df_hosvi = pd.DataFrame()

        self.df_pre_cirugia = pd.DataFrame()
        self.df_cirugia = pd.DataFrame()
        self.df_pre_inter = pd.DataFrame()
        self.df_inter = pd.DataFrame()
        self.df_pre_consulta = pd.DataFrame()
        self.df_consulta = pd.DataFrame()
        self.df_pendientes = pd.DataFrame()

    def process(self):
        self._log("Iniciando Neurocirugía...")
        self.load_data()
        self.process_sin_nombre()
        self.process_anulados()
        self.parse_relacion_medico()
        self.process_duplicados()
        self.build_sheet2()
        self.build_pre()
        self.build_observacion()
        self.export()
        self._log("Neurocirugía finalizado correctamente.")

    def load_data(self):
        self._log("Cargando archivo Excel de Neurocirugía...")

        xls = pd.ExcelFile(self.input_path)
        sheet_names = xls.sheet_names
        upper_map = {self._safe_str(s).upper(): s for s in sheet_names}

        for cand in self.SHEET_MAIN_CANDIDATES:
            if cand in upper_map:
                self.sheet_main_name = upper_map[cand]
                break
        if not self.sheet_main_name:
            self.sheet_main_name = sheet_names[0]

        self.sheet_rel_cir_name = self._find_sheet_name(sheet_names, ["cirugia"])
        self.sheet_rel_inter_name = (
            self._find_sheet_name(sheet_names, ["interconsultas", "evoluciones"])
            or self._find_sheet_name(sheet_names, ["interconsulta", "evoluciones"])
            or self._find_sheet_name(sheet_names, ["interconsulta", "evolucion"])
        )
        self.sheet_rel_consulta_name = self._find_sheet_name(sheet_names, ["consulta", "externa"])
        self.sheet_hosvi_name = self._find_sheet_name(sheet_names, ["hosvireport"])

        raw_main = pd.read_excel(self.input_path, sheet_name=self.sheet_main_name, header=None)
        header_idx = self._find_main_header_row(raw_main)
        self.df_main = pd.read_excel(self.input_path, sheet_name=self.sheet_main_name, header=header_idx)
        self.df_main.columns = [self._clean_col_name(c) for c in self.df_main.columns]
        self.df_main = self.df_main.dropna(how="all").reset_index(drop=True)
        self.df_main["_source_row_id"] = range(len(self.df_main))
        self.colmap_main = self._resolve_main_columns(self.df_main.columns.tolist())

        if self.sheet_rel_cir_name:
            self.df_rel_cirugia = self._load_sheet(self.sheet_rel_cir_name)
        if self.sheet_rel_inter_name:
            self.df_rel_inter = self._load_sheet(self.sheet_rel_inter_name)
        if self.sheet_rel_consulta_name:
            self.df_rel_consulta = self._load_sheet(self.sheet_rel_consulta_name)
        if self.sheet_hosvi_name:
            self.df_hosvi = self._load_sheet(self.sheet_hosvi_name)

    def process_sin_nombre(self):
        idc = self.colmap_main["identificacion"]
        nom = self.colmap_main["nombre"]
        mask = self.df_main[idc].isna() | self.df_main[nom].isna()
        self.df_sin_nombre = self.df_main[mask].copy()

    def process_anulados(self):
        base = self._get_working_base_excluding([self.df_sin_nombre])

        fac = self.colmap_main["factura"]
        fecha = self.colmap_main["fecha_servicio"]
        proc = self.colmap_main["codigo_procedimiento"]
        saldo = self.colmap_main["saldo"]

        tmp = base.copy()
        tmp["_fact"] = tmp[fac].map(self._safe_str).str.strip()
        tmp["_fecha"] = pd.to_datetime(tmp[fecha], errors="coerce").dt.normalize()
        tmp["_proc"] = tmp[proc].map(self._normalize_code)
        tmp["_saldo_num"] = pd.to_numeric(tmp[saldo], errors="coerce").fillna(0)

        tmp["_key_anul"] = (
            tmp["_fact"]
            + "|"
            + tmp["_fecha"].astype(str)
            + "|"
            + tmp["_proc"]
        )

        grp = tmp.groupby("_key_anul")["_saldo_num"].agg(total="sum", min_val="min", max_val="max")
        anul_keys = grp[
            (grp["total"].round(2) == 0) &
            (grp["min_val"] < 0) &
            (grp["max_val"] > 0)
        ].index

        self.df_anulados = tmp[tmp["_key_anul"].isin(anul_keys)].copy()

    def process_duplicados(self):
        base = self._get_working_base_excluding([self.df_sin_nombre, self.df_anulados])

        idc = self.colmap_main["identificacion"]
        proc = self.colmap_main["codigo_procedimiento"]
        fecha = self.colmap_main["fecha_servicio"]
        tipo_fac = self.colmap_main.get("tipo_fac")
        saldo = self.colmap_main["saldo"]

        tmp = base.copy()
        tmp["_id"] = tmp[idc].map(self._normalize_id)
        tmp["_proc"] = tmp[proc].map(self._normalize_code)
        tmp["_fecha"] = pd.to_datetime(tmp[fecha], errors="coerce").dt.normalize()
        tmp["_tipo_fac"] = (
            tmp[tipo_fac].map(self._safe_str).str.strip()
            if tipo_fac and tipo_fac in tmp.columns else ""
        )
        tmp["_saldo_num"] = pd.to_numeric(tmp[saldo], errors="coerce").fillna(0)

        tmp["_dup_key"] = (
            tmp["_id"]
            + "|"
            + tmp["_proc"]
            + "|"
            + tmp["_fecha"].astype(str)
        )

        # ==================================================
        # EXCEPCIONES CANTIDAD #2
        # Si el médico reportó explícitamente CANTIDAD #2,
        # no debe enviarse a DUPLICADOS.
        # ==================================================
        cantidad2_keys = set()

        if not self.df_rel_cirugia.empty:
            rel = self.df_rel_cirugia.copy()

            mask_cantidad2 = (
                rel["OBSERVACIONES_NORM"]
                .astype(str)
                .str.contains(
                    r"CANTIDAD\s*#?\s*2",
                    na=False,
                    regex=True
                )
            )

            rel_cantidad2 = rel[mask_cantidad2]

            if not rel_cantidad2.empty:
                cantidad2_keys = set(
                    rel_cantidad2["CC"].astype(str)
                    + "|"
                    + rel_cantidad2["CODIGO_NORM"].astype(str)
                )

        duplicados_idx = []

        for _, grupo in tmp.groupby("_dup_key", dropna=False):
            if len(grupo) <= 1:
                continue

            grupo = grupo.copy()

            # ==========================================
            # VALIDAR SI ES UN CASO CANTIDAD #2
            # ==========================================
            cc_proc_key = (
                str(grupo["_id"].iloc[0])
                + "|"
                + str(grupo["_proc"].iloc[0])
            )

            if cc_proc_key in cantidad2_keys:
                continue

            tiene_1 = (grupo["_tipo_fac"] == "1").any()
            tiene_999 = (grupo["_tipo_fac"] == "999").any()

            if tiene_1 and tiene_999:
                duplicados_idx.extend(
                    grupo[
                        grupo["_tipo_fac"] == "999"
                    ].index.tolist()
                )
                continue

            grupo_sorted = grupo.sort_values(
                ["_saldo_num", "_source_row_id"],
                ascending=[False, True]
            )

            keep_idx = grupo_sorted.head(1).index.tolist()

            drop_idx = [
                i
                for i in grupo.index
                if i not in keep_idx
            ]

            duplicados_idx.extend(drop_idx)

        self.df_duplicados = tmp[
            tmp.index.isin(duplicados_idx)
        ].copy()

    def build_sheet2(self):
        self.df_sheet2 = self._get_working_base_excluding(
            [self.df_sin_nombre, self.df_anulados, self.df_duplicados]
        ).copy()

        id_col = self.colmap_main["identificacion"]
        proc_col = self.colmap_main["codigo_procedimiento"]
        fecha_col = self.colmap_main["fecha_servicio"]
        nombre_col = self.colmap_main["nombre"]
        contrato_col = self.colmap_main.get("contrato")
        saldo_col = self.colmap_main["saldo"]

        self.df_sheet2["CC"] = self.df_sheet2[id_col].map(self._normalize_id)
        self.df_sheet2["CODIGO_CUPS"] = self.df_sheet2[proc_col].map(self._normalize_code)
        self.df_sheet2["FECHA_FMT"] = self.df_sheet2[fecha_col].map(self._format_date)
        self.df_sheet2["COLUMNA"] = self.df_sheet2["CC"] + self.df_sheet2["CODIGO_CUPS"]
        # Clave de cirugía con fecha: un procedimiento solo se paga el día en que está facturado.
        self.df_sheet2["_CLAVE_FECHA"] = self.df_sheet2["COLUMNA"] + "|" + self.df_sheet2["FECHA_FMT"]
        self.df_sheet2["COLUMNA_FECHA"] = (
            self.df_sheet2["CC"]
            + self.df_sheet2["FECHA_FMT"]
        )
        self.df_sheet2["NOMBRE_NORMALIZADO"] = self.df_sheet2[nombre_col].map(self._normalize_name)
        self.df_sheet2["EPS_SHEET2"] = (
            self.df_sheet2[contrato_col].map(self._safe_str).str.upper().str.strip()
            if contrato_col and contrato_col in self.df_sheet2.columns else ""
        )
        self.df_sheet2["VALOR_BASE"] = pd.to_numeric(self.df_sheet2[saldo_col], errors="coerce").fillna(0)

    def parse_relacion_medico(self):
        if not self.df_rel_cirugia.empty:
            self.df_rel_cirugia = self._normalize_relacion_cirugia(self.df_rel_cirugia)
        if not self.df_rel_inter.empty:
            self.df_rel_inter = self._normalize_relacion_inter(self.df_rel_inter)
        if not self.df_rel_consulta.empty:
            self.df_rel_consulta = self._normalize_relacion_consulta(self.df_rel_consulta)
        if not self.df_hosvi.empty:
            self.df_hosvi = self._normalize_hosvi(self.df_hosvi)

    def build_pre(self):
        self.build_pre_cirugia()
        self.build_cirugia()
        self.build_pre_interconsultas()
        self.build_interconsultas()
        self.build_pre_consulta()
        self.build_consulta_externa()
        self.build_pendientes()

    def build_pre_cirugia(self):

        if self.df_sheet2.empty:
            self.df_pre_cirugia = pd.DataFrame()
            return

        keys_rel = set(
            self.df_rel_cirugia["_CLAVE_FECHA"]
            .dropna()
            .astype(str)
        )

        df = self.df_sheet2[
            self.df_sheet2["_CLAVE_FECHA"]
            .astype(str)
            .isin(keys_rel)
        ].copy()

        if df.empty:
            self.df_pre_cirugia = pd.DataFrame()
            return

        df["VALOR"] = (
            pd.to_numeric(
                df["VALOR_BASE"],
                errors="coerce"
            )
            .fillna(0)
        )

        df["PREAUTORIZACION"] = "PREAUTORIZACION"

        df["RELACION MEDICO"] = "RELACION MEDICO"
        
        # ==================================================
        # IDENTIFICAR PROCEDIMIENTOS DOBLES REALES
        # ==================================================

        df["ES_DOBLE_REAL"] = False

        if not self.df_rel_cirugia.empty:

            rel = self.df_rel_cirugia.copy()

            mask_cantidad2 = (
                rel["OBSERVACIONES_NORM"]
                .astype(str)
                .str.contains(
                    r"CANTIDAD\s*#?\s*2",
                    na=False,
                    regex=True
                )
            )

            rel_cantidad2 = rel[mask_cantidad2].copy()

            if not rel_cantidad2.empty:

                keys_cantidad2 = set(
                    rel_cantidad2["CC"].astype(str)
                    + "|"
                    + rel_cantidad2["CODIGO_NORM"].astype(str)
                    + "|"
                    + rel_cantidad2["FECHA"].astype(str)
                )

                df["_KEY_DOBLE"] = (
                    df["CC"].astype(str)
                    + "|"
                    + df["CODIGO_CUPS"].astype(str)
                    + "|"
                    + df["FECHA_FMT"].astype(str)
                )

                for key, grupo in df.groupby("_KEY_DOBLE"):

                    if key not in keys_cantidad2:
                        continue

                    if len(grupo) < 2:
                        continue

                    valores = (
                        grupo["VALOR_BASE"]
                        .dropna()
                        .astype(float)
                        .unique()
                    )

                    if len(valores) >= 2:
                        df.loc[
                            grupo.index,
                            "ES_DOBLE_REAL"
                        ] = True

                df.drop(
                    columns=["_KEY_DOBLE"],
                    inplace=True,
                    errors="ignore"
                )
                
        
        # LLAVE UNICA PARA PROCEDIMIENTOS DOBLES REALES
        # ==================================================

        df["COLUMNA_REAL"] = df["_CLAVE_FECHA"]

        mask_doble = (
            df["ES_DOBLE_REAL"] == True
        )

        if mask_doble.any():

            contador = (
                df[mask_doble]
                .groupby(["CC", "CODIGO_CUPS", "FECHA_FMT"])
                .cumcount()
                + 1
            )

            df.loc[
                mask_doble,
                "COLUMNA_REAL"
            ] = (
                df.loc[
                    mask_doble,
                    "_CLAVE_FECHA"
                ]
                + "_"
                + contador.astype(str)
            )
             
        self.df_pre_cirugia = df

    def build_cirugia(self):
        if self.df_rel_cirugia.empty:
            self.df_cirugia = pd.DataFrame()
            return

        df = self.df_rel_cirugia.copy()
        
        # ==================================================
        # EXPANDIR PROCEDIMIENTOS DOBLES REALES
        # ==================================================

        filas_extra = []

        if not self.df_pre_cirugia.empty:

            dobles = self.df_pre_cirugia[
                self.df_pre_cirugia["ES_DOBLE_REAL"] == True
            ].copy()

            if not dobles.empty:

                for key, grupo in dobles.groupby(
                    ["CC", "CODIGO_CUPS", "FECHA_FMT"]
                ):

                    rel_match = df[
                        (df["CC"] == str(key[0]))
                        &
                        (df["CODIGO_NORM"] == str(key[1]))
                        &
                        (df["FECHA"] == str(key[2]))
                    ]

                    if rel_match.empty:
                        continue

                    fila_base = rel_match.iloc[0]

                    grupo = grupo.sort_values(
                        "VALOR_BASE",
                        ascending=False
                    )

                    for _, fila_pre in grupo.iterrows():

                        nueva = fila_base.copy()

                        nueva["VALOR_NETO_REAL"] = (
                            fila_pre["VALOR_BASE"]
                        )

                        nueva["COLUMNA_REAL"] = (
                            fila_pre["COLUMNA_REAL"]
                        )

                        filas_extra.append(nueva)

        if filas_extra:

            df_dobles = pd.DataFrame(filas_extra)

            nuevas_filas = []

            for _, fila in df.iterrows():

                key_actual = (
                    str(fila["CC"])
                    + "|"
                    + str(fila["CODIGO_NORM"])
                    + "|"
                    + str(fila["FECHA"])
                )

                match = df_dobles[
                    (
                        df_dobles["CC"].astype(str)
                        + "|"
                        + df_dobles["CODIGO_NORM"].astype(str)
                        + "|"
                        + df_dobles["FECHA"].astype(str)
                    )
                    == key_actual
                ]

                if not match.empty:

                    for _, fila_doble in match.iterrows():
                        nuevas_filas.append(fila_doble)

                else:

                    nuevas_filas.append(fila)

            df = pd.DataFrame(nuevas_filas).reset_index(drop=True)
        
        pre_map = {}

        if not self.df_pre_cirugia.empty:

            # Casos normales
            pre_map.update(
                self.df_pre_cirugia
                .drop_duplicates(
                    subset=["_CLAVE_FECHA"],
                    keep="first"
                )
                .set_index("_CLAVE_FECHA")["VALOR_BASE"]
                .to_dict()
            )

            # Casos dobles reales
            if "COLUMNA_REAL" in self.df_pre_cirugia.columns:

                pre_map.update(
                    self.df_pre_cirugia[
                        self.df_pre_cirugia["ES_DOBLE_REAL"] == True
                    ]
                    .set_index("COLUMNA_REAL")["VALOR_BASE"]
                    .to_dict()
                )

        df["RELACION MEDICO"] = "RELACION MEDICO"
        
        df["KEY_PRE"] = df["_CLAVE_FECHA"]

        if "COLUMNA_REAL" in df.columns:

            mask_real = (
                df["COLUMNA_REAL"]
                .notna()
            )

            df.loc[
                mask_real,
                "KEY_PRE"
            ] = df.loc[
                mask_real,
                "COLUMNA_REAL"
            ]

        df["PREAUTORIZACION"] = df["KEY_PRE"].map(
            lambda x: "PREAUTORIZACION"
            if str(x) in pre_map
            else "#N/A"
        )

        # ==========================================
        # VALORES
        # ==========================================

        df["VALOR NETO"] = (
            df["KEY_PRE"]
            .map(pre_map)
            .fillna(0)
        )

        df["VALOR BRUTO 100%"] = df["VALOR NETO"].map(
            lambda v: (
                float(v) / 0.8
            )
            if pd.notna(v) and float(v) != 0
            else 0
        )

        df["VALOR CON EL 20%"] = (
            df["VALOR BRUTO 100%"] * 0.20
        )

        df["CANTIDAD 2"] = (
            df["OBSERVACIONES_NORM"]
            .astype(str)
            .str.contains(
                "CANTIDAD #2",
                na=False
            )
            .map(
                {
                    True: 2,
                    False: 1
                }
            )
            .astype(int)
        )

        # ==========================================
        # DOBLES REALES YA ESTAN DUPLICADOS EN FILAS
        # ==========================================

        if "COLUMNA_REAL" in df.columns:

            mask_doble_real = (
                df["COLUMNA_REAL"]
                .astype(str)
                .str.contains("_")
            )

            df.loc[
                mask_doble_real,
                "CANTIDAD 2"
            ] = 1

        df["%"] = pd.Series(dtype="float")

        df["VALOR A PAGAR"] = 0.0

        # Marcador interno
        df["_OBSERVACION_GENERAL"] = ""

        # ==========================================
        # REGLA NUEVA:
        # MAYOR VALOR = 100%
        # RESTO FACTURADOS = 60%
        # ==========================================

        # El 100% / 60% se aplica por paciente y por día: cada día es una operación nueva.
        for cc, idxs in df.groupby(
            ["CC", "FECHA"],
            dropna=False
        ).groups.items():

            grupo = df.loc[
                list(idxs)
            ].copy()

            grupo["_cantidad_num"] = (
                pd.to_numeric(
                    grupo["CANTIDAD 2"],
                    errors="coerce"
                )
                .fillna(1)
            )

            grupo["VALOR_X_CANT"] = (
                pd.to_numeric(
                    grupo["VALOR NETO"],
                    errors="coerce"
                )
                .fillna(0)
                * grupo["_cantidad_num"]
            )

            grupo["_pre_rank"] = (
                grupo["PREAUTORIZACION"]
                .eq("PREAUTORIZACION")
                .astype(int)
            )

            grupo = grupo.sort_values(
                [
                    "_pre_rank",
                    "VALOR_X_CANT",
                    "VALOR NETO"
                ],
                ascending=[
                    False,
                    False,
                    False
                ]
            )

            orden = grupo.index.tolist()

            for pos, idx in enumerate(orden):

                if (
                    df.loc[idx, "PREAUTORIZACION"]
                    != "PREAUTORIZACION"
                ):
                    continue

                if pos == 0:
                    df.loc[idx, "%"] = 100
                else:
                    df.loc[idx, "%"] = 60

        # ==========================================
        # VALOR A PAGAR
        # ==========================================

        cantidad_num = (
            pd.to_numeric(
                df["CANTIDAD 2"],
                errors="coerce"
            )
            .fillna(1)
        )

        porcentaje_num = (
            pd.to_numeric(
                df["%"],
                errors="coerce"
            )
            .fillna(0)
        )

        df["VALOR A PAGAR"] = (
            pd.to_numeric(
                df["VALOR NETO"],
                errors="coerce"
            )
            .fillna(0)
            * cantidad_num
            * (porcentaje_num / 100.0)
        )

        # ==========================================
        # ORDEN DE COLUMNAS
        # ==========================================

        base_cols = []

        self._asegurar_fecha_atencion(df)

        for alias in [
            "N°",
            "N",
            "FECHA ATENCION",
            "DOCUMENTO",
            "NOMBRES Y APELLIDOS",
            "EPS",
            "CODIGO",
            "PROCEDIMIENTO",
            "OBSERVACIONES",
        ]:

            col = self._find_matching_column(
                df.columns.tolist(),
                [alias]
            )

            if (
                col
                and col not in base_cols
                and str(col).strip() != ""
            ):
                base_cols.append(col)

        liquidacion_cols = [
            "VALOR BRUTO 100%",
            "VALOR CON EL 20%",
            "VALOR NETO",
            "CANTIDAD 2",
            "%",
            "VALOR A PAGAR",
        ]

        control_cols = [
            "COLUMNA",
            "RELACION MEDICO",
            "PREAUTORIZACION",
        ]

        internal_cols = [
            "_OBSERVACION_GENERAL"
        ]

        self.df_cirugia = df[
            base_cols
            + liquidacion_cols
            + control_cols
            + internal_cols
        ].copy()

    def build_pre_interconsultas(self):

        codigo_col = self.colmap_main["codigo_procedimiento"]

        df_inter_sheet2 = self.df_sheet2[
            self.df_sheet2[codigo_col]
            .astype(str)
            .str.strip()
            .isin([
                "890473",
                "890602",
                "890502"
            ])
        ].copy()

        keys_sheet2 = set(
            df_inter_sheet2["COLUMNA_FECHA"]
            .dropna()
            .astype(str)
        )

        # ==================================================
        # PACIENTES FACTURADOS Y VISTOS
        # TOMANDO EL FORMATO ORIGINAL DE SHEET(2)
        # ==================================================

        rel_keys = set(
            self.df_rel_inter["COLUMNA"]
            .dropna()
            .astype(str)
        )

        self.df_pre_inter = df_inter_sheet2[
            df_inter_sheet2["COLUMNA_FECHA"]
            .astype(str)
            .isin(rel_keys)
        ].copy()

        # ==================================================
        # MAPAS DESDE SHEET(2)
        # ==================================================

        val_map = (
            df_inter_sheet2
            .drop_duplicates(
                subset=["COLUMNA_FECHA"],
                keep="first"
            )
            .set_index(
                "COLUMNA_FECHA"
            )["VALOR_BASE"]
            .to_dict()
        )

        tipo_fac_col = self.colmap_main.get("tipo_fac")
        factura_col = self.colmap_main.get("factura")

        # ==================================================
        # DATOS PACIENTES VISTOS
        # ==================================================

        self.df_pre_inter["VALOR"] = (
            self.df_pre_inter["VALOR_BASE"]
        )

        self.df_pre_inter["COLUMNA"] = (
            self.df_pre_inter["COLUMNA_FECHA"]
        )

        self.df_pre_inter["PREAUTORIZACION"] = (
            "PREAUTORIZACION"
        )

        self.df_pre_inter["RELACION MEDICO"] = (
            "RELACION MEDICO"
        )

        # ==================================================
        # PACIENTES FACTURADOS
        # PERO NO VISTOS POR EL MEDICO
        # ==================================================

        unmatched = df_inter_sheet2[
            df_inter_sheet2["COLUMNA_FECHA"]
            .isin(
                keys_sheet2 - rel_keys
            )
        ].copy()

        # ==================================================
        # YA VIENEN FILTRADOS POR:
        # 890473 INTERCONSULTA
        # 890602 CUIDADO
        # 890502 JUNTA MEDICA
        # ==================================================

        unmatched["COLUMNA"] = (
            unmatched["COLUMNA_FECHA"]
        )

        unmatched["VALOR"] = (
            unmatched["VALOR_BASE"]
        )

        unmatched["RELACION MEDICO"] = ""

        unmatched["PREAUTORIZACION"] = (
            "PREAUTORIZACION"
        )

        if tipo_fac_col:
            unmatched["TIPO FAC"] = (
                unmatched[tipo_fac_col]
            )

        if factura_col:
            unmatched["NO FAC"] = (
                unmatched[factura_col]
            )

        # ==================================================
        # COMPLETAR CAMPOS PARA PACIENTES NO VISTOS
        # ==================================================

        id_col = self.colmap_main["identificacion"]
        nombre_col = self.colmap_main["nombre"]
        codigo_col = self.colmap_main["codigo_procedimiento"]

        unmatched["DOCUMENTO"] = unmatched[id_col]
        unmatched["NOMBRES Y APELLIDOS"] = unmatched[nombre_col]
        unmatched["EPS"] = unmatched["EPS_SHEET2"]
        unmatched["CODIGO"] = unmatched[codigo_col]

        # IMPORTANTE:
        # Aquí se conserva el nombre real del procedimiento
        unmatched["PROCEDIMIENTO"] = (
            unmatched["PROCEDIMIENTO"]
        )

        unmatched["FECHA ATENCION"] = (
            unmatched["FECHA_FMT"]
        )

        unmatched["OBSERVACIONES"] = ""

        # ==================================================
        # UNIR TODO
        # ==================================================

        for col in self.df_pre_inter.columns:
            if col not in unmatched.columns:
                unmatched[col] = ""

        for col in unmatched.columns:
            if col not in self.df_pre_inter.columns:
                self.df_pre_inter[col] = ""

        unmatched = unmatched[
            self.df_pre_inter.columns
        ]

        self.df_pre_inter = pd.concat(
            [
                self.df_pre_inter,
                unmatched
            ],
            ignore_index=True
        )

        # ==================================================
        # LIMPIAR COLUMNAS TECNICAS
        # ==================================================

        cols_remove = [
            "CC",
            "CODIGO_CUPS",
            "FECHA_FMT",
            "COLUMNA_FECHA",
            "VALOR_BASE",
            "NOMBRE_NORMALIZADO",
            "EPS_SHEET2",
        ]

        self.df_pre_inter = self.df_pre_inter[
            [
                c
                for c in self.df_pre_inter.columns
                if c not in cols_remove
            ]
        ]

    def build_interconsultas(self):
        if self.df_rel_inter.empty:
            self.df_inter = pd.DataFrame()
            return

        df = self.df_rel_inter.copy()

        pre_map = (
            self.df_pre_inter.drop_duplicates(subset=["COLUMNA"], keep="first")
            .set_index("COLUMNA")["VALOR"]
            .to_dict()
            if not self.df_pre_inter.empty else {}
        )

        # Igual que CONSULTA EXTERNA: mostrar valor bruto al 100%, 20% y valor neto.
        df["VALOR NETO"] = df["COLUMNA"].map(pre_map).fillna(0)
        df["VALOR BRUTO 100%"] = df["VALOR NETO"].map(
            lambda v: (float(v) / 0.8) if pd.notna(v) and float(v) != 0 else 0
        )
        df["VALOR DEL 20%"] = df["VALOR BRUTO 100%"] * 0.20
        df["RELACION MEDICO"] = "RELACION MEDICO"
        df["PREAUTORIZACION"] = df["COLUMNA"].map(
            lambda x: "PREAUTORIZACION" if str(x) in pre_map else "#N/A"
        )

        fecha_atencion_agregada = self._asegurar_fecha_atencion(df)

        helper_cols_ocultar = {
            "FECHA",
            "CC",
            "NOMBRE",
            "EPS_NORM",
            "CODIGO_NORM",
            "PROCEDIMIENTO_NORM",
        }

        original_cols = [
            c for c in df.columns
            if c not in helper_cols_ocultar
            and c not in {
                "VALOR", "VALOR NETO", "VALOR BRUTO 100%", "VALOR DEL 20%",
                "COLUMNA", "PREAUTORIZACION", "RELACION MEDICO"
            }
            and not str(c).startswith("_")
        ]

        if fecha_atencion_agregada:
            original_cols = self._ubicar_fecha_atencion(original_cols)

        extras = [
            "VALOR BRUTO 100%",
            "VALOR DEL 20%",
            "VALOR NETO",
            "COLUMNA",
            "PREAUTORIZACION",
            "RELACION MEDICO",
        ]

        self.df_inter = df[original_cols + extras].copy()

    def build_pre_consulta(self):

        if self.df_rel_consulta.empty or self.df_sheet2.empty:
            self.df_pre_consulta = pd.DataFrame()
            return

        proc_txt = (
            self.df_sheet2["PROCEDIMIENTO"].map(self._normalize_name)
            if "PROCEDIMIENTO" in self.df_sheet2.columns
            else pd.Series("", index=self.df_sheet2.index)
        )

        mask_consulta = proc_txt.isin({
            "CONSULTA DE CONTROL O DE SEGUIMIENTO POR ESPECIALISTA EN NEUROCIRUGIA",
            "CONSULTA DE PRIMERA VEZ POR ESPECIALISTA EN NEUROCIRUGIA",
        })

        df_consulta_sheet2 = self.df_sheet2[
            mask_consulta
        ].copy()

        if df_consulta_sheet2.empty:
            self.df_pre_consulta = pd.DataFrame()
            return

        df_consulta_sheet2["COLUMNA_CONSULTA"] = (
            df_consulta_sheet2["CC"].astype(str)
            + df_consulta_sheet2["FECHA_FMT"].astype(str)
        )

        # ==========================================
        # PACIENTES VISTOS POR EL MEDICO
        # ==========================================

        rel_keys = set(
            self.df_rel_consulta["COLUMNA"]
            .dropna()
            .astype(str)
        )

        self.df_pre_consulta = df_consulta_sheet2[
            df_consulta_sheet2["COLUMNA_CONSULTA"]
            .astype(str)
            .isin(rel_keys)
        ].copy()

        self.df_pre_consulta["VALOR"] = (
            pd.to_numeric(
                self.df_pre_consulta["VALOR_BASE"],
                errors="coerce"
            ).fillna(0)
        )

        self.df_pre_consulta["COLUMNA"] = (
            self.df_pre_consulta["COLUMNA_CONSULTA"]
        )

        self.df_pre_consulta["PREAUTORIZACION"] = (
            "PREAUTORIZACION"
        )

        self.df_pre_consulta["RELACION MEDICO"] = (
            "RELACION MEDICO"
        )

        # ==========================================
        # PACIENTES FACTURADOS
        # PERO NO VISTOS POR EL MEDICO
        # ==========================================

        sheet2_keys = set(
            df_consulta_sheet2["COLUMNA_CONSULTA"]
            .dropna()
            .astype(str)
        )

        unmatched = df_consulta_sheet2[
            df_consulta_sheet2["COLUMNA_CONSULTA"]
            .astype(str)
            .isin(sheet2_keys - rel_keys)
        ].copy()

        unmatched["VALOR"] = (
            pd.to_numeric(
                unmatched["VALOR_BASE"],
                errors="coerce"
            ).fillna(0)
        )

        unmatched["COLUMNA"] = (
            unmatched["COLUMNA_CONSULTA"]
        )

        unmatched["PREAUTORIZACION"] = (
            "PREAUTORIZACION"
        )

        unmatched["RELACION MEDICO"] = ""

        # ==========================================
        # UNIFICAR COLUMNAS
        # ==========================================

        for col in self.df_pre_consulta.columns:
            if col not in unmatched.columns:
                unmatched[col] = ""

        for col in unmatched.columns:
            if col not in self.df_pre_consulta.columns:
                self.df_pre_consulta[col] = ""

        unmatched = unmatched[
            self.df_pre_consulta.columns
        ]

        self.df_pre_consulta = pd.concat(
            [
                self.df_pre_consulta,
                unmatched
            ],
            ignore_index=True
        )

    def build_consulta_externa(self):
        if self.df_rel_consulta.empty:
            self.df_consulta = pd.DataFrame()
            return

        df = self.df_rel_consulta.copy()
        pre_map = (
            self.df_pre_consulta.drop_duplicates(subset=["COLUMNA"], keep="first")
            .set_index("COLUMNA")["VALOR"]
            .to_dict()
            if not self.df_pre_consulta.empty else {}
        )

        df["VALOR NETO"] = df["COLUMNA"].map(pre_map).fillna(0)
        df["VALOR BRUTO 100%"] = df["VALOR NETO"].map(
            lambda v: (float(v) / 0.8) if pd.notna(v) and float(v) != 0 else 0
        )
        df["VALOR DEL 20%"] = df["VALOR BRUTO 100%"] * 0.20
        df["RELACION MEDICO"] = "RELACION MEDICO"
        df["PREAUTORIZACION"] = df["COLUMNA"].map(
            lambda x: "PREAUTORIZACION" if str(x) in pre_map else "#N/A"
        )

        fecha_atencion_agregada = self._asegurar_fecha_atencion(df)

        helper_cols_ocultar = {
            "FECHA", "CC", "NOMBRE", "EPS_NORM", "FECHA_COL",
        }
        original_cols = [
            c for c in df.columns
            if c not in helper_cols_ocultar
            and c not in {"VALOR NETO", "VALOR BRUTO 100%", "VALOR DEL 20%", "COLUMNA", "PREAUTORIZACION", "RELACION MEDICO"}
            and not str(c).startswith("_")
        ]
        if fecha_atencion_agregada:
            original_cols = self._ubicar_fecha_atencion(original_cols)
        extras = ["VALOR BRUTO 100%", "VALOR DEL 20%", "VALOR NETO", "COLUMNA", "PREAUTORIZACION", "RELACION MEDICO"]
        self.df_consulta = df[original_cols + extras].copy()

    def build_pendientes(self):
        # Pendientes = lo que está en la relación médica pero no aparece en preautorización.
        # Ya no se excluyen registros por observaciones de no facturable.
        cols_pre_cx = set()
        if not self.df_pre_cirugia.empty:
            cols_pre_cx = set(self.df_pre_cirugia["_CLAVE_FECHA"].dropna().astype(str))

        pend_cx = pd.DataFrame()
        if not self.df_rel_cirugia.empty:
            # Un día de cirugía queda pendiente cuando NO tiene ningún procedimiento facturado
            # ese día. Si el día tiene facturado algo (Facturación factura máximo 2 por paciente
            # y día), los demás procedimientos de ese día no se envían a pendientes.
            dias_con_pre_cx = set()
            if cols_pre_cx and "CC" in self.df_rel_cirugia.columns:
                rel_facturada = self.df_rel_cirugia.loc[
                    self.df_rel_cirugia["_CLAVE_FECHA"].astype(str).isin(cols_pre_cx)
                ]
                dias_con_pre_cx = set(
                    rel_facturada["CC"].astype(str) + "|" + rel_facturada["FECHA"].astype(str)
                )

            clave_dia = (
                self.df_rel_cirugia["CC"].astype(str) + "|" + self.df_rel_cirugia["FECHA"].astype(str)
            )
            pend_cx = self.df_rel_cirugia[~clave_dia.isin(dias_con_pre_cx)].copy()

        cols_pre_inter = set()
        if not self.df_pre_inter.empty:
            cols_pre_inter = set(self.df_pre_inter["COLUMNA"].dropna().astype(str))

        pend_int = pd.DataFrame()
        if not self.df_rel_inter.empty:
            pend_int = self.df_rel_inter[
                ~self.df_rel_inter["COLUMNA"].astype(str).isin(cols_pre_inter)
            ].copy()

        out_cx = pd.DataFrame()
        if not pend_cx.empty:
            out_cx = pd.DataFrame({
                "TIPO": ["PROCEDIMIENTO"] * len(pend_cx),
                "FECHA": pend_cx["FECHA"].values,
                "CC": pend_cx["CC"].values,
                "NOMBRE": pend_cx["NOMBRE"].values,
                "EPS": (pend_cx["EPS_NORM"].values if "EPS_NORM" in pend_cx.columns else [""] * len(pend_cx)),
                "CODIGO": (pend_cx["CODIGO_NORM"].values if "CODIGO_NORM" in pend_cx.columns else [""] * len(pend_cx)),
                "PROCEDIMIENTO": (pend_cx["PROCEDIMIENTO_NORM"].values if "PROCEDIMIENTO_NORM" in pend_cx.columns else [""] * len(pend_cx)),
                "COLUMNA": pend_cx["COLUMNA"].values,
                "OBSERVACION": [""] * len(pend_cx),
            })

        cols_pre_consulta = set()
        if not self.df_pre_consulta.empty:
            cols_pre_consulta = set(self.df_pre_consulta["COLUMNA"].dropna().astype(str))

        pend_cons = pd.DataFrame()
        if not self.df_rel_consulta.empty:
            pend_cons = self.df_rel_consulta[
                ~self.df_rel_consulta["COLUMNA"].astype(str).isin(cols_pre_consulta)
            ].copy()

        out_int = pd.DataFrame()
        if not pend_int.empty:
            out_int = pd.DataFrame({
                "TIPO": ["INTERCONSULTA / CUIDADO"] * len(pend_int),
                "FECHA": pend_int["FECHA"].values,
                "CC": pend_int["CC"].values,
                "NOMBRE": pend_int["NOMBRE"].values,
                "EPS": (pend_int["EPS_NORM"].values if "EPS_NORM" in pend_int.columns else [""] * len(pend_int)),
                "CODIGO": (pend_int["CODIGO_NORM"].values if "CODIGO_NORM" in pend_int.columns else [""] * len(pend_int)),
                "PROCEDIMIENTO": (pend_int["PROCEDIMIENTO_NORM"].values if "PROCEDIMIENTO_NORM" in pend_int.columns else [""] * len(pend_int)),
                "COLUMNA": pend_int["COLUMNA"].values,
                "OBSERVACION": [""] * len(pend_int),
            })

        # CONSULTA EXTERNA es opcional: si la hoja no existe o no trae pacientes,
        # no hay pendientes de consulta (antes esto se caía con el error 'FECHA').
        if pend_cons.empty:
            pend_cons = pd.DataFrame(
                columns=["FECHA", "CC", "NOMBRE", "EPS_NORM", "CODIGO_NORM", "PROCEDIMIENTO_NORM", "COLUMNA"]
            )

        out_cons = pd.DataFrame({
            "TIPO": ["CONSULTA EXTERNA"] * len(pend_cons),
            "FECHA": pend_cons["FECHA"].values,
            "CC": pend_cons["CC"].values,
            "NOMBRE": pend_cons["NOMBRE"].values,
            "EPS": (
                pend_cons["EPS_NORM"].values
                if "EPS_NORM" in pend_cons.columns
                else [""] * len(pend_cons)
            ),
            "CODIGO": (
                pend_cons["CODIGO_NORM"].values
                if "CODIGO_NORM" in pend_cons.columns
                else [""] * len(pend_cons)
            ),
            "PROCEDIMIENTO": (
                pend_cons["PROCEDIMIENTO_NORM"].values
                if "PROCEDIMIENTO_NORM" in pend_cons.columns
                else ["CONSULTA EXTERNA"] * len(pend_cons)
            ),
            "COLUMNA": pend_cons["COLUMNA"].values,
            "OBSERVACION": [""] * len(pend_cons),
        })

        self.df_pendientes = pd.concat([out_cx, out_int, out_cons], ignore_index=True)

    def build_observacion(self):
        return

    def export(self):
        self._log("Exportando archivo Neurocirugía...")
        with pd.ExcelWriter(self.output_path, engine="openpyxl") as writer:
            self._clean(self.df_anulados).to_excel(writer, sheet_name=self.OUT_ANULADOS, index=False)
            self._clean(self.df_duplicados).to_excel(writer, sheet_name=self.OUT_DUPLICADOS, index=False)
            self._sheet2_export_view().to_excel(writer, sheet_name=self.OUT_SHEET2, index=False)
            self._clean(self.df_hosvi).to_excel(writer, sheet_name=self.SHEET_HOSVI, index=False)
            self._pre_cirugia_export_view().to_excel(writer, sheet_name=self.OUT_PRE_CIRUGIA, index=False)
            self._clean(self.df_cirugia).to_excel(writer, sheet_name=self.OUT_CIRUGIA, index=False)
            self._pre_inter_export_view().to_excel(writer, sheet_name=self.OUT_PRE_INTER, index=False)
            self._clean(self.df_inter).to_excel(writer, sheet_name=self.OUT_INTER, index=False)
            self._pre_consulta_export_view().to_excel(writer, sheet_name=self.OUT_PRE_CONSULTA, index=False)
            self._clean(self.df_consulta).to_excel(writer, sheet_name=self.OUT_CONSULTA, index=False)
            self._clean(self.df_pendientes).to_excel(writer, sheet_name=self.OUT_PEND, index=False)

            wb = writer.book
            for name in [
                self.OUT_ANULADOS,
                self.OUT_DUPLICADOS,
                self.OUT_SHEET2,
                self.SHEET_HOSVI,
                self.OUT_PRE_CIRUGIA,
                self.OUT_CIRUGIA,
                self.OUT_PRE_INTER,
                self.OUT_INTER,
                self.OUT_PRE_CONSULTA,
                self.OUT_CONSULTA,
                self.OUT_PEND,
            ]:
                if name in wb.sheetnames:
                    self._apply_pro_style(wb[name])

            if self.OUT_CIRUGIA in wb.sheetnames:
                self._add_cirugia_total_and_resumen(wb[self.OUT_CIRUGIA])

            if self.OUT_INTER in wb.sheetnames:
                self._add_inter_total_and_resumen(wb[self.OUT_INTER])

            if self.OUT_CONSULTA in wb.sheetnames:
                self._add_consulta_total_and_resumen(wb[self.OUT_CONSULTA])

            if self.OUT_PEND in wb.sheetnames:
                self._format_pendientes_sheet(wb[self.OUT_PEND])

            # La hoja original de Hosvital (Sheet0) va primero y sin modificar.
            self._agregar_hoja_original(wb)
  

    def _load_sheet(self, sheet_name):
        raw = pd.read_excel(self.input_path, sheet_name=sheet_name, header=None)

        sheet_u = self._safe_str(sheet_name).strip().upper()
        if sheet_u == "HOSVIREPORT":
            header_idx = self._find_hosvi_header_row(raw)
        elif "CONSULTA" in sheet_u and "EXTERNA" in sheet_u:
            header_idx = self._find_consulta_header_row(raw)
        else:
            header_idx = self._find_generic_header_row(raw)

        df = pd.read_excel(self.input_path, sheet_name=sheet_name, header=header_idx)
        df.columns = [self._clean_col_name(c) for c in df.columns]
        return df.dropna(how="all").reset_index(drop=True)

    def _normalize_relacion_cirugia(self, df):
        out = df.copy()
        out.columns = [self._clean_col_name(c) for c in out.columns]

        col_fecha = self._required_col(out.columns.tolist(), ["FECHA ATENCION", "FECHA"])
        col_fecha_servicio = self._find_matching_column(
            out.columns.tolist(),
            ["FECHA DEL SERVICIO"]
        )
        col_cc = self._required_col(out.columns.tolist(), ["DOCUMENTO", "CC", "CEDULA"])
        col_nom = self._required_col(out.columns.tolist(), ["NOMBRES Y APELLIDOS", "NOMBRE"])
        col_eps = self._required_col(out.columns.tolist(), ["EPS"])
        col_cod = self._required_col(out.columns.tolist(), ["CODIGO"])
        col_proc = self._required_col(out.columns.tolist(), ["PROCEDIMIENTO"])
        col_obs = self._find_matching_column(out.columns.tolist(), ["OBSERVACIONES", "OBSERVACION"])

        out["_FECHA_ATENCION_ORIGINAL"] = out[col_fecha]
        if col_fecha_servicio:
            out["FECHA"] = out[col_fecha_servicio].map(
                self._format_date
            )
        else:
            out["FECHA"] = out[col_fecha].map(
                self._format_date
            )
        out["CC"] = out[col_cc].map(self._normalize_id)
        out["NOMBRE"] = out[col_nom].map(self._normalize_name)
        out["EPS_NORM"] = out[col_eps].map(self._safe_str).str.upper().str.strip()
        out["CODIGO_NORM"] = out[col_cod].map(self._normalize_code)
        out["PROCEDIMIENTO_NORM"] = out[col_proc].map(self._safe_str).str.upper().str.strip()
        out["OBSERVACIONES_NORM"] = out[col_obs].map(self._safe_str).str.upper().str.strip() if col_obs else ""
        out["COLUMNA"] = out["CC"] + out["CODIGO_NORM"]
        out["_CLAVE_FECHA"] = out["COLUMNA"] + "|" + out["FECHA"]

        out = out[(out["CC"] != "") & (out["CODIGO_NORM"] != "")].copy()

        # Si el médico marca CANTIDAD #2 y además repite la línea del mismo procedimiento
        # (misma cédula, código y fecha), la marca ya representa las dos unidades: se deja
        # una sola línea. Si no, la línea repetida se pagaría como una tercera unidad.
        marcada = out["OBSERVACIONES_NORM"].astype(str).str.contains(
            r"CANTIDAD\s*#?\s*2", na=False, regex=True
        )
        grupo = out["CC"] + "|" + out["CODIGO_NORM"] + "|" + out["FECHA"]
        sobrantes = []
        for _, idxs in out.groupby(grupo).groups.items():
            idxs = list(idxs)
            if len(idxs) < 2 or not marcada.loc[idxs].any():
                continue
            conservar = next(i for i in idxs if marcada.loc[i])
            sobrantes.extend(i for i in idxs if i != conservar)
        if sobrantes:
            out = out.drop(index=sobrantes)

        return out.reset_index(drop=True)

    def _normalize_relacion_inter(self, df):
        out = df.copy()
        out.columns = [self._clean_col_name(c) for c in out.columns]

        col_fecha = self._required_col(out.columns.tolist(), ["FECHA ATENCION", "FECHA"])
        col_cc = self._required_col(out.columns.tolist(), ["DOCUMENTO", "CC", "CEDULA"])
        col_nom = self._required_col(out.columns.tolist(), ["NOMBRES Y APELLIDOS", "NOMBRE"])
        col_eps = self._required_col(out.columns.tolist(), ["EPS"])
        col_cod = self._required_col(out.columns.tolist(), ["CODIGO"])
        col_proc = self._required_col(out.columns.tolist(), ["PROCEDIMIENTO"])

        out["_FECHA_ATENCION_ORIGINAL"] = out[col_fecha]
        out["FECHA"] = out[col_fecha].map(self._format_date)
        out["CC"] = out[col_cc].map(self._normalize_id)
        out["NOMBRE"] = out[col_nom].map(self._normalize_name)
        out["EPS_NORM"] = out[col_eps].map(self._safe_str).str.upper().str.strip()
        out["CODIGO_NORM"] = out[col_cod].map(self._normalize_code)
        out["PROCEDIMIENTO_NORM"] = out[col_proc].map(self._safe_str).str.upper().str.strip()
        out["COLUMNA"] = out["CC"] + out["FECHA"]

        out = out[(out["CC"] != "") & (out["CODIGO_NORM"] != "")].copy()
        return out.reset_index(drop=True)

    def _normalize_relacion_consulta(self, df):
        out = df.copy()
        out.columns = [self._clean_col_name(c) for c in out.columns]

        col_fecha = self._required_col(out.columns.tolist(), ["FECHA ATENCION", "FECHA"])
        col_cc = self._required_col(out.columns.tolist(), ["DOCUMENTO", "CC", "CEDULA"])
        col_nom = self._required_col(out.columns.tolist(), ["NOMBRES Y APELLIDOS", "NOMBRE"])
        col_eps = self._required_col(out.columns.tolist(), ["EPS"])

        out["_FECHA_ATENCION_ORIGINAL"] = out[col_fecha]
        out["FECHA"] = out[col_fecha].map(self._format_date)
        out["CC"] = out[col_cc].map(self._normalize_id)
        out["NOMBRE"] = out[col_nom].map(self._normalize_name)
        out["EPS_NORM"] = out[col_eps].map(self._safe_str).str.upper().str.strip()
        out["COLUMNA"] = out["CC"] + out["FECHA"]

        out = out[(out["CC"] != "") & (out["FECHA"] != "")].copy()
        return out.reset_index(drop=True)

    def _normalize_hosvi(self, df):
        out = df.copy()
        out.columns = [self._clean_col_name(c) for c in out.columns]
        return out.dropna(how="all").reset_index(drop=True)

    def _sheet2_export_view(self):
        if self.df_sheet2 is None or self.df_sheet2.empty:
            return pd.DataFrame()

        ocultar = {
            "CC",
            "CODIGO_CUPS",
            "FECHA_FMT",
            "COLUMNA",
            "NOMBRE_NORMALIZADO",
            "EPS_SHEET2",
            "VALOR_BASE",
        }
        cols = [c for c in self.df_sheet2.columns if c not in ocultar and not str(c).startswith("_")]
        return self.df_sheet2[cols].copy()

    def _pre_cirugia_export_view(self):

        if self.df_pre_cirugia is None or self.df_pre_cirugia.empty:
            return pd.DataFrame()

        ocultar = {
            "CC",
            "CODIGO_CUPS",
            "FECHA_FMT",
            "NOMBRE_NORMALIZADO",
            "EPS_SHEET2",
            "VALOR_BASE",
        }

        original_cols = [
            c
            for c in self.df_pre_cirugia.columns
            if c not in ocultar
            and c not in {
                "VALOR",
                "COLUMNA",
                "PREAUTORIZACION",
                "RELACION MEDICO"
            }
            and not str(c).startswith("_")
        ]

        # ==========================================
        # INSERTAR COLUMNAS DESPUÉS DE
        # FECHA DEL SERVICIO
        # ==========================================

        fecha_servicio_col = None

        for col in original_cols:
            if str(col).strip().upper() == "FECHA DEL SERVICIO":
                fecha_servicio_col = col
                break

        if fecha_servicio_col:

            pos = original_cols.index(fecha_servicio_col) + 1

            original_cols[pos:pos] = [
                "COLUMNA",
                "PREAUTORIZACION",
                "RELACION MEDICO"
            ]

        # ==========================================
        # AGREGAR VALOR DESPUÉS DE SALDO
        # ==========================================

        saldo_col = None

        for col in original_cols:
            if str(col).strip().upper() == "SALDO":
                saldo_col = col
                break

        if saldo_col and "VALOR" in self.df_pre_cirugia.columns:

            pos = original_cols.index(saldo_col) + 1

            original_cols.insert(
                pos,
                "VALOR"
            )

        return self.df_pre_cirugia[
            [
                c
                for c in original_cols
                if c in self.df_pre_cirugia.columns
            ]
        ].copy()

    def _pre_consulta_export_view(self):
        if self.df_pre_consulta is None or self.df_pre_consulta.empty:
            return pd.DataFrame()

        ocultar = {
            "CC",
            "CODIGO_CUPS",
            "FECHA_FMT",
            "COLUMNA_CONSULTA",
            "NOMBRE_NORMALIZADO",
            "EPS_SHEET2",
            "VALOR_BASE",
        }

        original_cols = [
            c
            for c in self.df_pre_consulta.columns
            if c not in ocultar
            and c not in {
                "VALOR",
                "COLUMNA",
                "PREAUTORIZACION",
                "RELACION MEDICO"
            }
            and not str(c).startswith("_")
        ]

        cols_finales = []

        for col in original_cols:
            cols_finales.append(col)

            if str(col).strip().upper() == "FECHA DEL SERVICIO":
                cols_finales.extend([
                    "COLUMNA",
                    "PREAUTORIZACION",
                    "RELACION MEDICO"
                ])

        # Si por alguna razón no existe FECHA DEL SERVICIO
        # igual agrega las columnas al final
        for col in [
            "COLUMNA",
            "PREAUTORIZACION",
            "RELACION MEDICO"
        ]:
            if (
                col in self.df_pre_consulta.columns
                and col not in cols_finales
            ):
                cols_finales.append(col)

        if (
            "VALOR" in self.df_pre_consulta.columns
            and "VALOR" not in cols_finales
        ):
            cols_finales.append("VALOR")

        return self.df_pre_consulta[
            [c for c in cols_finales if c in self.df_pre_consulta.columns]
        ].copy()

    def _resolve_main_columns(self, columns):
        aliases = {
            "tipo_fac": ["TIPO FAC"],
            "factura": ["NO FAC", "FACTURA"],
            "identificacion": ["IDENTIFICACION PACIENTE"],
            "nombre": ["NOMBRE PACIENTE"],
            "codigo_procedimiento": ["CODIGO PROCEDIMIENTO", "CODIGO PROC"],
            "procedimiento": ["PROCEDIMIENTO"],
            "fecha_servicio": ["FECHA DEL SERVICIO"],
            "saldo": ["SALDO", "VLR. A AUTORIZAR"],
            "contrato": ["CONTRATO"],
        }
        out = {}
        for key, opts in aliases.items():
            col = self._find_matching_column(columns, opts)
            if not col and key in {"factura", "identificacion", "nombre", "codigo_procedimiento", "fecha_servicio", "saldo"}:
                raise ValueError(f"No se encontró la columna requerida '{key}' en Sheet0.")
            out[key] = col
        return out

    def _find_main_header_row(self, raw):
        for idx in range(min(20, len(raw))):
            txt = " | ".join(self._clean_col_name(v).upper() for v in raw.iloc[idx].tolist())
            if "IDENTIFICACION PACIENTE" in txt and "CODIGO PROCEDIMIENTO" in txt:
                return idx
        return 0

    def _find_generic_header_row(self, raw):
        for idx in range(min(20, len(raw))):
            txt = " | ".join(self._clean_col_name(v).upper() for v in raw.iloc[idx].tolist())
            if "CODIGO" in txt and ("DOCUMENTO" in txt or "CC" in txt or "FECHA" in txt):
                return idx
        return 0

    def _find_consulta_header_row(self, raw):
        for idx in range(min(25, len(raw))):
            txt = " | ".join(self._clean_col_name(v).upper() for v in raw.iloc[idx].tolist())
            if ("FECHA" in txt and ("DOCUMENTO" in txt or "CC" in txt or "CEDULA" in txt) and "EPS" in txt):
                return idx
        return self._find_generic_header_row(raw)

    def _find_hosvi_header_row(self, raw):
        for idx in range(min(25, len(raw))):
            txt = " | ".join(self._clean_col_name(v).upper() for v in raw.iloc[idx].tolist())
            if (
                ("FACTURA" in txt or "FACT" in txt)
                and ("COD_PROCED" in txt or "COD PROCED" in txt or "PROCEDIMIENTO" in txt)
                and ("%_FACTURADO" in txt or "% FACTURADO" in txt or "FACTURADO" in txt)
            ):
                return idx
        return 0

    def _find_sheet_name(self, sheet_names, includes):
        for s in sheet_names:
            name = self._safe_str(s).lower()
            if all(k.lower() in name for k in includes):
                return s
        return None

    def _required_col(self, columns, aliases):
        col = self._find_matching_column(columns, aliases)
        if not col:
            raise ValueError(f"No se encontró ninguna de las columnas requeridas: {aliases}")
        return col

    def _asegurar_fecha_atencion(self, df):
        """Garantiza la columna FECHA ATENCION en las hojas de salida.

        Si la relación del médico trae esa fecha con otro encabezado (por ejemplo "FECHA",
        que el sistema reemplaza por una fecha normalizada), se recupera el valor original.
        Esta columna nunca debe desaparecer de CIRUGIA, INTERCONSULTAS ni CONSULTA EXTERNA.
        """
        if self._find_matching_column(df.columns.tolist(), ["FECHA ATENCION"]):
            return False
        if "_FECHA_ATENCION_ORIGINAL" in df.columns:
            df["FECHA ATENCION"] = df["_FECHA_ATENCION_ORIGINAL"]
            return True
        return False

    def _ubicar_fecha_atencion(self, columnas):
        """Pone FECHA ATENCION justo después de N° (o de primera) si se agregó al final."""
        if "FECHA ATENCION" not in columnas:
            return columnas
        columnas = [c for c in columnas if c != "FECHA ATENCION"]
        pos = 0
        for i, c in enumerate(columnas):
            if str(c).strip().upper() in {"N°", "N", "N°."}:
                pos = i + 1
                break
        columnas.insert(pos, "FECHA ATENCION")
        return columnas

    def _normalize_code(self, value):
        txt = self._safe_str(value).replace(".0", "")
        return re.sub(r"\D", "", txt)

    def _normalize_id(self, value):
            if pd.isna(value):
                return ""

            try:

                # Maneja notación científica de Excel
                if isinstance(value, (float, int)):

                    return str(
                        int(value)
                    )

                txt = str(value).strip()

                if "E+" in txt.upper():

                    return str(
                        int(float(txt))
                    )

                txt = txt.replace(".0", "")

                return re.sub(
                    r"\D",
                    "",
                    txt
                )

            except Exception:

                txt = str(value)

                return re.sub(
                    r"\D",
                    "",
                    txt
                )

    def _format_date(self, value):
        dt = pd.to_datetime(value, errors="coerce", dayfirst=True)
        if pd.isna(dt):
            return ""
        return dt.strftime("%d/%m/%Y")

    def _safe_str(self, value):
        if pd.isna(value):
            return ""
        return str(value)

    def _apply_pro_style(self, ws):
        header_fill = PatternFill("solid", fgColor="D9EAF7")
        thin = Side(style="thin", color="B7C9D6")
        ws.freeze_panes = "A2"
        if ws.max_row >= 1:
            ws.auto_filter.ref = ws.dimensions
            for cell in ws[1]:
                cell.font = Font(bold=True)
                cell.fill = header_fill
        for row in ws.iter_rows():
            for cell in row:
                cell.alignment = Alignment(vertical="top", horizontal="left", wrap_text=True)
                cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
        for col in ws.columns:
            length = max(len(self._safe_str(c.value)) for c in col)
            ws.column_dimensions[col[0].column_letter].width = min(max(length + 2, 12), 35)

    def _add_cirugia_total_and_resumen(self, ws):
        if self.df_cirugia is None or self.df_cirugia.empty:
            return

        total_valor_total = pd.to_numeric(
            self.df_cirugia["VALOR A PAGAR"], errors="coerce"
        ).fillna(0).sum()

        rel_total = len(self.df_rel_cirugia) if self.df_rel_cirugia is not None else 0

        pre_total = len(
            self.df_cirugia[
                self.df_cirugia["PREAUTORIZACION"].astype(str).str.contains("PREAUTORIZACION", na=False)
            ]
        ) if "PREAUTORIZACION" in self.df_cirugia.columns else 0

        no_fact_total = len(
            self.df_cirugia[
                self.df_cirugia["_OBSERVACION_GENERAL"].astype(str).str.contains(
                    "LA EPS SOLO SE RECONOCE 2 PROCEDIMIENTOS X PACIENTE",
                    na=False
                )
            ]
        ) if "_OBSERVACION_GENERAL" in self.df_cirugia.columns else 0

        dif_total = rel_total - pre_total - no_fact_total

        start_row = ws.max_row + 3

        ws.cell(start_row, 2, "RELACION MEDICO")
        ws.cell(start_row, 3, rel_total)

        ws.cell(start_row + 1, 2, "PREAUTORIZACION")
        ws.cell(start_row + 1, 3, pre_total)

        ws.cell(start_row + 2, 2, "NO FACTURABLE")
        ws.cell(start_row + 2, 3, no_fact_total)

        ws.cell(start_row + 3, 2, "DIF")
        ws.cell(start_row + 3, 3, dif_total)

        # ubicar TOTAL debajo de la columna VALOR TOTAL
        headers = {ws.cell(1, c).value: c for c in range(1, ws.max_column + 1)}
        col_valor_total = headers.get("VALOR A PAGAR", ws.max_column - 1)

        ws.cell(start_row, col_valor_total - 1, "TOTAL")
        ws.cell(start_row, col_valor_total, total_valor_total)

        self._style_resumen_box(ws, start_row, 2, 3, rows=4)
        self._style_total_box(ws, start_row, col_valor_total - 1, col_valor_total)

    def _style_resumen_box(self, ws, start_row, label_col, value_col, rows=4):
        thin = Side(style="thin", color="000000")
        red_font = Font(color="FF0000", bold=False)
        normal_font = Font(bold=False)

        for r in range(start_row, start_row + rows):
            for c in range(label_col, value_col + 1):
                cell = ws.cell(r, c)
                cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)

        ws.cell(start_row + rows - 1, label_col).font = red_font
        ws.cell(start_row + rows - 1, value_col).font = red_font

        for r in range(start_row, start_row + rows - 1):
            ws.cell(r, label_col).font = normal_font
            ws.cell(r, value_col).font = normal_font

    def _style_total_box(self, ws, row, label_col, value_col):
        thin = Side(style="thin", color="000000")
        red_font = Font(color="FF0000", bold=True)

        for c in range(label_col, value_col + 1):
            cell = ws.cell(row, c)
            cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
            cell.font = red_font
            
    def _pre_inter_export_view(self):

        if self.df_pre_inter is None or self.df_pre_inter.empty:
            return pd.DataFrame()

        helper_cols_ocultar = {
            "FECHA",
            "CC",
            "NOMBRE",
            "EPS_NORM",
            "CODIGO_NORM",
            "PROCEDIMIENTO_NORM",

            # columnas técnicas que no deben salir
            "ESTADO",
            "FUENTE INFORMACIÓN",
            "VLR.DES.ADMITIVO - DES.ADMITIVO EJE",
            "IMPTO.GEN - IMPTO. EJE",
            "VLR.LIQ - AUT. EJE",
            "IMPUESTO GENERADO",
            "VLR. AUTORIZADO",
            "VLR. AUTORIZAR ORG",
            "VLR. GLOSA",
            "VLR.LIQ",
        }

        original_cols = [
            c
            for c in self.df_pre_inter.columns
            if c not in helper_cols_ocultar
            and c not in {
                "VALOR",
                "COLUMNA",
                "PREAUTORIZACION",
                "RELACION MEDICO"
            }
            and not str(c).startswith("_")
        ]

        # ==========================================
        # INSERTAR COLUMNAS DESPUÉS DE
        # FECHA DEL SERVICIO
        # ==========================================

        fecha_servicio_col = None

        for col in original_cols:
            if str(col).strip().upper() == "FECHA DEL SERVICIO":
                fecha_servicio_col = col
                break

        if fecha_servicio_col:

            pos = original_cols.index(fecha_servicio_col) + 1

            original_cols[pos:pos] = [
                "COLUMNA",
                "PREAUTORIZACION",
                "RELACION MEDICO"
            ]

        # ==========================================
        # INSERTAR VALOR DESPUÉS DE SALDO
        # ==========================================

        saldo_col = None

        for col in original_cols:
            if str(col).strip().upper() == "SALDO":
                saldo_col = col
                break

        if saldo_col and "VALOR" in self.df_pre_inter.columns:

            pos = original_cols.index(saldo_col) + 1

            original_cols.insert(
                pos,
                "VALOR"
            )

        return self.df_pre_inter[
            [
                c
                for c in original_cols
                if c in self.df_pre_inter.columns
            ]
        ].copy()
        
    def _add_inter_total_and_resumen(self, ws):
        if self.df_inter is None or self.df_inter.empty:
            return

        valor_col = "VALOR NETO" if "VALOR NETO" in self.df_inter.columns else "VALOR"

        total_valor = pd.to_numeric(
            self.df_inter[valor_col], errors="coerce"
        ).fillna(0).sum()

        rel_total = len(self.df_rel_inter) if self.df_rel_inter is not None else 0

        pre_total = len(
            self.df_inter[
                self.df_inter["PREAUTORIZACION"].astype(str).str.contains("PREAUTORIZACION", na=False)
            ]
        ) if "PREAUTORIZACION" in self.df_inter.columns else 0

        dif_total = rel_total - pre_total

        start_row = ws.max_row + 3

        ws.cell(start_row, 2, "RELACION MEDICO")
        ws.cell(start_row, 3, rel_total)

        ws.cell(start_row + 1, 2, "PREAUTORIZACION")
        ws.cell(start_row + 1, 3, pre_total)

        ws.cell(start_row + 2, 2, "DIF")
        ws.cell(start_row + 2, 3, dif_total)

        headers = {ws.cell(1, c).value: c for c in range(1, ws.max_column + 1)}
        col_valor = headers.get(valor_col, ws.max_column - 1)

        ws.cell(start_row, col_valor - 1, "TOTAL")
        ws.cell(start_row, col_valor, total_valor)

        self._style_resumen_box(ws, start_row, 2, 3, rows=3)
        self._style_total_box(ws, start_row, col_valor - 1, col_valor)

    def _add_consulta_total_and_resumen(self, ws):
        if self.df_consulta is None or self.df_consulta.empty:
            return

        total_valor = pd.to_numeric(
            self.df_consulta["VALOR NETO"], errors="coerce"
        ).fillna(0).sum()

        rel_total = len(self.df_rel_consulta) if self.df_rel_consulta is not None else 0
        pre_total = len(
            self.df_consulta[
                self.df_consulta["PREAUTORIZACION"].astype(str).str.contains("PREAUTORIZACION", na=False)
            ]
        ) if "PREAUTORIZACION" in self.df_consulta.columns else 0
        pendientes_total = rel_total - pre_total
        dif_total = rel_total - pre_total - pendientes_total

        start_row = ws.max_row + 3
        ws.cell(start_row, 2, "RELACION MEDICO")
        ws.cell(start_row, 3, rel_total)
        ws.cell(start_row + 1, 2, "PREAUTORIZACION")
        ws.cell(start_row + 1, 3, pre_total)
        ws.cell(start_row + 2, 2, "PENDIENTES")
        ws.cell(start_row + 2, 3, pendientes_total)
        ws.cell(start_row + 3, 2, "DIF")
        ws.cell(start_row + 3, 3, dif_total)

        headers = {ws.cell(1, c).value: c for c in range(1, ws.max_column + 1)}
        col_valor = headers.get("VALOR NETO", ws.max_column - 1)
        ws.cell(start_row, col_valor - 1, "TOTAL")
        ws.cell(start_row, col_valor, total_valor)

        self._style_resumen_box(ws, start_row, 2, 3, rows=4)
        self._style_total_box(ws, start_row, col_valor - 1, col_valor)
        
    def _format_pendientes_sheet(self, ws):
        from openpyxl.styles import PatternFill

        red_font = Font(color="FF0000", bold=True)
        yellow_fill = PatternFill("solid", fgColor="FFF200")
        thin = Side(style="thin", color="000000")

        if self.df_pendientes is None or self.df_pendientes.empty:
            return

        tipo_series = self.df_pendientes["TIPO"].astype(str).str.upper().str.strip() if "TIPO" in self.df_pendientes.columns else pd.Series("", index=self.df_pendientes.index)

        df_proc = self.df_pendientes[
            tipo_series.str.contains("PROCEDIMIENTO", na=False)
        ].copy()

        df_inter = self.df_pendientes[
            tipo_series.str.contains("INTERCONSULTA|CUIDADO", na=False, regex=True)
        ].copy()

        df_consulta = self.df_pendientes[
            tipo_series.str.contains("CONSULTA EXTERNA", na=False, regex=True)
        ].copy()

        cols = ["TIPO", "FECHA", "CC", "NOMBRE", "EPS", "CODIGO", "PROCEDIMIENTO", "COLUMNA", "OBSERVACION"]

        ws.delete_rows(1, ws.max_row)
        current_row = 1

        ws.cell(current_row, 1, "PROCEDIMIENTOS PENDIENTES X FACTURAR-NEUROCIRUGIA")
        ws.cell(current_row, 1).font = red_font
        ws.cell(current_row, 1).fill = yellow_fill
        current_row += 1

        if not df_proc.empty:
            for c_idx, col in enumerate(cols, start=1):
                ws.cell(current_row, c_idx, col)
                ws.cell(current_row, c_idx).font = Font(bold=True)
            current_row += 1

            for _, row in df_proc[cols].iterrows():
                for c_idx, col in enumerate(cols, start=1):
                    ws.cell(current_row, c_idx, row[col])
                current_row += 1
        else:
            ws.cell(current_row, 1, "SIN REGISTROS")
            current_row += 1

        current_row += 2

        ws.cell(current_row, 1, "PENDIENTES X FACTURAR INTERCONSULTAS Y CUIDADOS-NEUROCIRUGIA")
        ws.cell(current_row, 1).font = red_font
        ws.cell(current_row, 1).fill = yellow_fill
        current_row += 1

        if not df_inter.empty:
            for c_idx, col in enumerate(cols, start=1):
                ws.cell(current_row, c_idx, col)
                ws.cell(current_row, c_idx).font = Font(bold=True)
            current_row += 1

            for _, row in df_inter[cols].iterrows():
                for c_idx, col in enumerate(cols, start=1):
                    ws.cell(current_row, c_idx, row[col])
                current_row += 1
        else:
            ws.cell(current_row, 1, "SIN REGISTROS")
            current_row += 1

        current_row += 2

        ws.cell(current_row, 1, "PENDIENTES X FACTURAR CONSULTA EXTERNA-NEUROCIRUGIA")
        ws.cell(current_row, 1).font = red_font
        ws.cell(current_row, 1).fill = yellow_fill
        current_row += 1

        if not df_consulta.empty:
            for c_idx, col in enumerate(cols, start=1):
                ws.cell(current_row, c_idx, col)
                ws.cell(current_row, c_idx).font = Font(bold=True)
            current_row += 1

            for _, row in df_consulta[cols].iterrows():
                for c_idx, col in enumerate(cols, start=1):
                    ws.cell(current_row, c_idx, row[col])
                current_row += 1
        else:
            ws.cell(current_row, 1, "SIN REGISTROS")

        for row in ws.iter_rows():
            for cell in row:
                if cell.value not in (None, ""):
                    cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
                    cell.alignment = Alignment(vertical="top", horizontal="left", wrap_text=True)

        for col in ws.columns:
            length = max(len(self._safe_str(c.value)) for c in col)
            ws.column_dimensions[col[0].column_letter].width = min(max(length + 2, 12), 35)

    # =========================================================
    # RESUMEN PARA LA PANTALLA
    # =========================================================

    def resumen_metricas(
        self,
        output_file: str,
    ) -> dict:
        registros = len(self.df_sheet2) if hasattr(self, "df_sheet2") else 0

        # "No facturables" en Neurocirugía = lo que el médico relacionó y no aparece facturado
        # (filas de PENDIENTES X FACT). Antes se buscaba una observación que nunca se llenaba y daba siempre 0.
        no_fact = 0
        if hasattr(self, "df_pendientes") and self.df_pendientes is not None:
            no_fact = int(len(self.df_pendientes))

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

        if hasattr(self, "df_hosvi") and not self.df_hosvi.empty:
            hojas_generadas.insert(3, "HOSVIREPORT")

        return {
            "registros": registros,
            "no_facturables": no_fact,
            "pendientes_total": no_fact,  # lo que el Historial llama "Pendientes x fact"
            "hojas_generadas": hojas_generadas,
            "output_file_name": Path(output_file).name,
        }
