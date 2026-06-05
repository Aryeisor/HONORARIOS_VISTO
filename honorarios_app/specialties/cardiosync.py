import os
import re
from datetime import datetime

import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from honorarios_app.specialties.base_vistos import BaseVistos


class CardiosyncVistos(BaseVistos):
    SHEET_MAIN_CANDIDATES = ["SHEET0", "SHEET(0)"]
    SHEET_REL_CONS = "consulta"
    SHEET_REL_DISP = "revision dispositivos"

    OUT_SHEET2 = "sheet(2)"
    OUT_DUPLICADOS = "DUPLICADOS"
    OUT_ANULADOS = "ANULADOS"
    OUT_PRE_CONS = "PRE CONSULTA"
    OUT_PRE_DISP = "PRE DISPOSITIVOS"
    OUT_CONS = "consulta"
    OUT_DISP = "revision dispositivos"
    OUT_PART = "PARTICULARES"
    OUT_PEND = "PENDIENTES X FACT"
    OUT_TOTAL = "PEDIR FACT"

    CONSULTA_CODES = {"890228", "89022801", "89022802", "89022803", "890402", "890602"}
    DEVICE_VALUE_MAP = {
        "378501": 40000.0,
        "378502": 50000.0,
        "378503": 50000.0,
        "378504": 50000.0,
    }

    def __init__(self, input_path, output_path, progress_cb=None):
        super().__init__(input_path, output_path, progress_cb)
        self.df_relacion_consulta = pd.DataFrame()
        self.df_relacion_dispositivos = pd.DataFrame()
        self.df_particulares = pd.DataFrame()
        self.df_pre_consulta = pd.DataFrame()
        self.df_pre_dispositivos = pd.DataFrame()
        self.df_out_consulta = pd.DataFrame()
        self.df_out_dispositivos = pd.DataFrame()
        self.df_total = pd.DataFrame()

        self.sheet_main_name = None
        self.sheet_rel_cons_name = None
        self.sheet_rel_disp_name = None
        self.month = None
        self.year = None
        self.colmap_main = {}

    def process(self):
        self._log("Iniciando procesamiento Cardiosync...")
        self.load_data()
        self.process_sin_nombre()
        self.process_anulados()
        self.process_duplicados()
        self.build_sheet2()
        self.parse_relacion_medico()
        self.build_pre()
        self.build_pendientes()
        self.export()
        self._log("Proceso Cardiosync finalizado correctamente.")

    def load_data(self):
        self._log("Cargando archivo Excel de Cardiosync...")

        xls = pd.ExcelFile(self.input_path)
        sheet_names = xls.sheet_names
        upper_map = {self._safe_str(s).upper(): s for s in sheet_names}

        for cand in self.SHEET_MAIN_CANDIDATES:
            if cand in upper_map:
                self.sheet_main_name = upper_map[cand]
                break
        if not self.sheet_main_name:
            raise ValueError("No se encontró la hoja Sheet0.")

        self.sheet_rel_cons_name = self._find_sheet_name(sheet_names, ["consulta"])
        self.sheet_rel_disp_name = self._find_sheet_name(sheet_names, ["revision", "dispositivo"])

        raw_main = pd.read_excel(self.input_path, sheet_name=self.sheet_main_name, header=None)
        header_idx = self._find_main_header_row(raw_main)
        self.df_main = pd.read_excel(self.input_path, sheet_name=self.sheet_main_name, header=header_idx)
        self.df_main.columns = [self._clean_col_name(c) for c in self.df_main.columns]
        self.df_main = self.df_main.dropna(how="all").reset_index(drop=True)
        self.df_main["_source_row_id"] = range(len(self.df_main))
        self.colmap_main = self._resolve_main_columns(self.df_main.columns.tolist())

        if self.sheet_rel_cons_name and self.sheet_rel_disp_name:
            rel_source = self.input_path
        else:
            rel_source = self._find_companion_relacion_file()
            if rel_source:
                rel_xls = pd.ExcelFile(rel_source)
                rel_names = rel_xls.sheet_names
                self.sheet_rel_cons_name = self.sheet_rel_cons_name or self._find_sheet_name(rel_names, ["consulta"])
                self.sheet_rel_disp_name = self.sheet_rel_disp_name or self._find_sheet_name(
                    rel_names, ["revision", "dispositivo"]
                )
            else:
                raise ValueError(
                    "No se encontraron las hojas de relación médica (consulta / revision dispositivos) ni un archivo compañero en la misma carpeta."
                )

        if not self.sheet_rel_cons_name or not self.sheet_rel_disp_name:
            raise ValueError("Faltan hojas obligatorias de relación médica: consulta y/o revision dispositivos.")

        self.df_relacion_consulta = self._load_relacion_sheet(rel_source, self.sheet_rel_cons_name)
        self.df_relacion_dispositivos = self._load_relacion_sheet(rel_source, self.sheet_rel_disp_name)
        self._infer_period()

    def process_sin_nombre(self):
        idc = self.colmap_main["identificacion"]
        nom = self.colmap_main["nombre"]
        tip = self.colmap_main.get("tip_id")

        mask = self.df_main[idc].isna() | self.df_main[nom].isna()
        if tip and tip in self.df_main.columns:
            mask = mask | self.df_main[tip].isna()

        self.df_sin_nombre = self.df_main[mask].copy()

    def process_anulados(self):

        base = self._get_working_base_excluding(
            [self.df_sin_nombre]
        )

        fac = self.colmap_main["factura"]

        saldo = self.colmap_main["saldo"]

        tmp = base.copy()

        # ==================================================
        # FACTURA LIMPIA
        # ==================================================

        tmp["_key"] = (
            tmp[fac]
            .astype(str)
            .str.strip()
        )

        tmp = tmp[
            tmp["_key"] != ""
        ].copy()

        # ==================================================
        # SALDO NUMERICO
        # ==================================================

        tmp["_saldo_num"] = pd.to_numeric(
            tmp[saldo],
            errors="coerce"
        ).fillna(0)

        # ==================================================
        # AGRUPAR FACTURAS
        # ==================================================

        grp = tmp.groupby("_key")["_saldo_num"].agg(
            total="sum",
            min_val="min",
            max_val="max"
        )

        # ==================================================
        # FACTURAS ANULADAS
        # ==================================================

        anul_keys = grp[
            (grp["total"].round(2) == 0)
            & (grp["min_val"] < 0)
            & (grp["max_val"] > 0)
        ].index

        # ==================================================
        # TRAER POSITIVOS Y NEGATIVOS
        # ==================================================

        self.df_anulados = tmp[
            tmp["_key"].isin(anul_keys)
        ].copy()

    def process_duplicados(self):
        base = self._get_working_base_excluding([self.df_sin_nombre, self.df_anulados])
        idc = self.colmap_main["identificacion"]
        proc = self.colmap_main["codigo_procedimiento"]
        fecha = self.colmap_main["fecha_servicio"]

        tmp = base.copy()
        tmp["_id"] = tmp[idc].map(self._normalize_id)
        tmp["_proc"] = tmp[proc].map(self._normalize_code)
        tmp["_fecha"] = pd.to_datetime(tmp[fecha], errors="coerce").dt.normalize()

        dup_mask = tmp.duplicated(["_id", "_proc", "_fecha"], keep="first")
        self.df_duplicados = tmp[dup_mask].copy()

    def build_sheet2(self):
        self.df_sheet2 = self._get_working_base_excluding(
            [self.df_sin_nombre, self.df_anulados, self.df_duplicados]
        ).copy()

        fecha_col = self.colmap_main["fecha_servicio"]
        id_col = self.colmap_main["identificacion"]
        proc_col = self.colmap_main["codigo_procedimiento"]
        contrato_col = self.colmap_main.get("contrato")
        nombre_col = self.colmap_main["nombre"]

        self.df_sheet2["CC"] = self.df_sheet2[id_col].map(self._normalize_id)
        self.df_sheet2["FECHA_FMT"] = self.df_sheet2[fecha_col].map(self._format_date)
        self.df_sheet2["COLUMNA AUXILIAR"] = self.df_sheet2["CC"] + self.df_sheet2["FECHA_FMT"]
        self.df_sheet2["CODIGO_CUPS"] = self.df_sheet2[proc_col].map(self._normalize_code)
        self.df_sheet2["NOMBRE_NORMALIZADO"] = self.df_sheet2[nombre_col].map(self._normalize_name)
        self.df_sheet2["EPS_SHEET2"] = (
            self.df_sheet2[contrato_col].map(self._safe_str).str.upper() if contrato_col else ""
        )

    def parse_relacion_medico(self):
        self.df_relacion_consulta = self._normalize_relacion_consulta(self.df_relacion_consulta)
        self.df_relacion_dispositivos = self._normalize_relacion_dispositivos(self.df_relacion_dispositivos)

    def build_pre(self):
        disp_pre_all = self.df_sheet2[
            self.df_sheet2["CODIGO_CUPS"].isin(self.DEVICE_VALUE_MAP.keys())
        ].copy()

        cons_pre_all = self.df_sheet2[
            ~self.df_sheet2["CODIGO_CUPS"].isin(self.DEVICE_VALUE_MAP.keys())
        ].copy()

        cons_keys_rel = set(
            self.df_relacion_consulta[
                "COLUMNA AUXILIAR"
            ].dropna().astype(str)
        )

        disp_keys_rel = set(
            self.df_relacion_dispositivos[
                "COLUMNA AUXILIAR"
            ].dropna().astype(str)
        )

        # ==================================================
        # CONSULTAS VISTAS
        # ==================================================

        pre_cons_match = cons_pre_all[
            cons_pre_all["COLUMNA AUXILIAR"]
            .astype(str)
            .isin(cons_keys_rel)
        ].copy()

        pre_cons_match["PREAUTORIZACION"] = "PREAUTORIZACION"

        pre_cons_match["RELACION MEDICO"] = "RELACION MEDICO"

        # ==================================================
        # CONSULTAS NO VISTAS
        # ==================================================

        pre_cons_unmatched = cons_pre_all[
            ~cons_pre_all["COLUMNA AUXILIAR"]
            .astype(str)
            .isin(cons_keys_rel)
        ].copy()

        pre_cons_unmatched["PREAUTORIZACION"] = "PREAUTORIZACION"

        pre_cons_unmatched["RELACION MEDICO"] = ""

        # ==================================================
        # UNIR CONSULTAS
        # ==================================================

        pre_cons_match = pd.concat(
            [
                pre_cons_match,
                pre_cons_unmatched
            ],
            ignore_index=True
        )

        # ==================================================
        # DISPOSITIVOS VISTOS
        # ==================================================

        pre_disp_match = disp_pre_all[
            disp_pre_all["COLUMNA AUXILIAR"]
            .astype(str)
            .isin(disp_keys_rel)
        ].copy()

        pre_disp_match["PREAUTORIZACION"] = "PREAUTORIZACION"

        pre_disp_match["RELACION MEDICO"] = "RELACION MEDICO"

        # ==================================================
        # DISPOSITIVOS NO VISTOS
        # ==================================================

        pre_disp_unmatched = disp_pre_all[
            ~disp_pre_all["COLUMNA AUXILIAR"]
            .astype(str)
            .isin(disp_keys_rel)
        ].copy()

        pre_disp_unmatched["PREAUTORIZACION"] = "PREAUTORIZACION"

        pre_disp_unmatched["RELACION MEDICO"] = ""

        # ==================================================
        # UNIR DISPOSITIVOS
        # ==================================================

        pre_disp_match = pd.concat(
            [
                pre_disp_match,
                pre_disp_unmatched
            ],
            ignore_index=True
        )

        self.df_pre_consulta = self._format_pre_sheet(pre_cons_match, tipo="consulta")
        self.df_pre_dispositivos = self._format_pre_sheet(pre_disp_match, tipo="dispositivo")

        saldo_col = self.colmap_main["saldo"]

        cons_map_valor = (
            pre_cons_match
            .drop_duplicates(subset=["COLUMNA AUXILIAR"], keep="first")
            .set_index("COLUMNA AUXILIAR")[saldo_col]
            .to_dict()
        )

        disp_map_valor = (
            pre_disp_match
            .drop_duplicates(subset=["COLUMNA AUXILIAR"], keep="first")
            .set_index("COLUMNA AUXILIAR")[saldo_col]
            .to_dict()
        )

        df_cons = self.df_relacion_consulta.copy()
        df_cons["RELACION MEDICO"] = "RELACION MEDICO"
        df_cons["PREAUTORIZACION"] = df_cons["COLUMNA AUXILIAR"].map(
            lambda x: "PREAUTORIZACION" if str(x) in cons_map_valor else "#N/A"
        )
        df_cons["VALOR"] = df_cons["COLUMNA AUXILIAR"].map(cons_map_valor)
        df_cons.loc[df_cons["ES_PARTICULAR"], "VALOR"] = 0
        df_cons["VALOR"] = pd.to_numeric(df_cons["VALOR"], errors="coerce").fillna(0)

        self.df_out_consulta = df_cons[
            [
                "FECHA", "CC", "NOMBRE", "EPS", "CONSULTAS",
                "COLUMNA AUXILIAR", "RELACION MEDICO", "PREAUTORIZACION", "VALOR"
            ]
        ].copy()

        df_disp = self.df_relacion_dispositivos.copy()
        df_disp["RELACION MEDICO"] = "RELACION MEDICO"
        df_disp["PREAUTORIZACION"] = df_disp["COLUMNA AUXILIAR"].map(
            lambda x: "PREAUTORIZACION" if str(x) in disp_map_valor else "#N/A"
        )
        df_disp["VALOR"] = df_disp["COLUMNA AUXILIAR"].map(disp_map_valor)
        df_disp.loc[df_disp["ES_PARTICULAR"], "VALOR"] = 0
        df_disp["VALOR"] = pd.to_numeric(df_disp["VALOR"], errors="coerce").fillna(0)

        self.df_out_dispositivos = df_disp[
            [
                "FECHA", "CC", "NOMBRE", "EPS", "DISPOSITIVO", "CASA DISPOSITIVO",
                "COLUMNA AUXILIAR", "RELACION MEDICO", "PREAUTORIZACION", "VALOR"
            ]
        ].copy()

        df_part_cons = df_cons[df_cons["ES_PARTICULAR"]].copy()
        df_part_disp = df_disp[df_disp["ES_PARTICULAR"]].copy()

        self.df_particulares = pd.concat([
            self._build_particulares_consulta(df_part_cons),
            self._build_particulares_dispositivos(df_part_disp),
        ], ignore_index=True)

        total_cons = df_cons[
            (~df_cons["ES_PARTICULAR"]) &
            (df_cons["PREAUTORIZACION"] == "PREAUTORIZACION")
        ][["FECHA", "CC", "NOMBRE", "EPS", "CONSULTAS", "VALOR"]].copy()
        total_cons["DISPOSITIVO"] = ""

        total_disp = df_disp[
            (~df_disp["ES_PARTICULAR"]) &
            (df_disp["PREAUTORIZACION"] == "PREAUTORIZACION")
        ][["FECHA", "CC", "NOMBRE", "EPS", "DISPOSITIVO", "VALOR", "CASA DISPOSITIVO"]].copy()

        total_disp = total_disp.rename(columns={
            "DISPOSITIVO": "CONSULTAS",
            "CASA DISPOSITIVO": "DISPOSITIVO"
        })

        self.df_total = pd.concat([total_cons, total_disp], ignore_index=True)

        if not self.df_total.empty:
            self.df_total["_tipo_sort"] = self.df_total["CONSULTAS"].astype(str).apply(
                lambda x: 0 if x.strip().upper() == "CONSULTAS" else 1
            )
            self.df_total["_fecha_sort"] = pd.to_datetime(
                self.df_total["FECHA"], dayfirst=True, errors="coerce"
            )
            self.df_total["_cc_sort"] = self.df_total["CC"].astype(str)

            self.df_total = (
                self.df_total
                .sort_values(["_tipo_sort", "_fecha_sort", "_cc_sort", "NOMBRE"])
                .drop(columns=["_tipo_sort", "_fecha_sort", "_cc_sort"])
                .reset_index(drop=True)
            )

    def build_pendientes(self):
        pend_cons = self.df_out_consulta[
            (~self.df_out_consulta["EPS"].astype(str).str.contains("PARTICULAR", na=False)) &
            (self.df_out_consulta["PREAUTORIZACION"] != "PREAUTORIZACION")
        ].copy()

        pend_disp = self.df_out_dispositivos[
            (~self.df_out_dispositivos["EPS"].astype(str).str.contains("PARTICULAR", na=False)) &
            (self.df_out_dispositivos["PREAUTORIZACION"] != "PREAUTORIZACION")
        ].copy()

        out_cons = pd.DataFrame()
        if not pend_cons.empty:
            out_cons["TIPO"] = "CONSULTA"
            out_cons["FECHA"] = pend_cons["FECHA"]
            out_cons["CC"] = pend_cons["CC"]
            out_cons["NOMBRE"] = pend_cons["NOMBRE"]
            out_cons["EPS"] = pend_cons["EPS"]
            out_cons["DETALLE"] = pend_cons["CONSULTAS"]
            out_cons["COLUMNA AUXILIAR"] = pend_cons["COLUMNA AUXILIAR"]

        out_disp = pd.DataFrame()
        if not pend_disp.empty:
            out_disp["TIPO"] = "DISPOSITIVO"
            out_disp["FECHA"] = pend_disp["FECHA"]
            out_disp["CC"] = pend_disp["CC"]
            out_disp["NOMBRE"] = pend_disp["NOMBRE"]
            out_disp["EPS"] = pend_disp["EPS"]
            out_disp["DETALLE"] = pend_disp["DISPOSITIVO"]
            out_disp["COLUMNA AUXILIAR"] = pend_disp["COLUMNA AUXILIAR"]

        self.df_pendientes = pd.concat([out_cons, out_disp], ignore_index=True)

    def build_observacion(self):
        return

    def export(self):
        self._log("Exportando archivo Cardiosync...")
        with pd.ExcelWriter(self.output_path, engine="openpyxl") as writer:
            self._clean(self.df_anulados).to_excel(writer, sheet_name=self.OUT_ANULADOS, index=False)
            self._clean(self.df_duplicados).to_excel(writer, sheet_name=self.OUT_DUPLICADOS, index=False)
            self._sheet2_export_view().to_excel(writer, sheet_name=self.OUT_SHEET2, index=False)
            self._clean(self.df_pre_consulta).to_excel(writer, sheet_name=self.OUT_PRE_CONS, index=False)
            self._clean(self.df_pre_dispositivos).to_excel(writer, sheet_name=self.OUT_PRE_DISP, index=False)
            self._clean(self.df_out_consulta).to_excel(writer, sheet_name=self.OUT_CONS, index=False)
            self._clean(self.df_out_dispositivos).to_excel(writer, sheet_name=self.OUT_DISP, index=False)
            self._clean(self.df_particulares).to_excel(writer, sheet_name=self.OUT_PART, index=False)
            self._clean(self.df_pendientes).to_excel(writer, sheet_name=self.OUT_PEND, index=False)
            self._clean(self.df_total).to_excel(writer, sheet_name=self.OUT_TOTAL, index=False)

            wb = writer.book
            for name in [
                self.OUT_PRE_CONS,
                self.OUT_PRE_DISP,
                self.OUT_CONS,
                self.OUT_DISP,
                self.OUT_PART,
                self.OUT_PEND,
                self.OUT_TOTAL,
            ]:
                if name in wb.sheetnames:
                    self._apply_pro_style(wb[name])

            if self.OUT_CONS in wb.sheetnames:
                self._add_resumen_consulta(wb[self.OUT_CONS])

            if self.OUT_DISP in wb.sheetnames:
                self._add_resumen_dispositivos(wb[self.OUT_DISP])

            if self.OUT_TOTAL in wb.sheetnames:
                self._add_total_pedir_fact(wb[self.OUT_TOTAL])

    def _load_relacion_sheet(self, path, sheet_name):
        raw = pd.read_excel(path, sheet_name=sheet_name, header=None)
        header_idx = self._find_relacion_header_row(raw)
        df = pd.read_excel(path, sheet_name=sheet_name, header=header_idx)
        df.columns = [self._clean_col_name(c) for c in df.columns]
        df = df.dropna(how="all").reset_index(drop=True)
        return df

    def _normalize_relacion_consulta(self, df):
        colmap = self._resolve_relacion_consulta_columns(df.columns.tolist())
        out = pd.DataFrame()
        out["FECHA"] = df[colmap["fecha"]].map(self._format_date)
        out["CC"] = df[colmap["cc"]].map(self._normalize_id)
        out["NOMBRE"] = df[colmap["nombre"]].map(self._normalize_name)
        out["EPS"] = df[colmap["eps"]].map(self._safe_str).str.upper().str.strip()
        out["CONSULTAS"] = "CONSULTAS"
        out["COLUMNA AUXILIAR"] = out["CC"] + out["FECHA"]
        out["ES_PARTICULAR"] = out["EPS"].str.contains("PARTICULAR", na=False)
        out = out[(out["CC"] != "") & (out["FECHA"] != "")].copy()
        out = out.drop_duplicates(subset=["COLUMNA AUXILIAR"], keep="first").reset_index(drop=True)
        return out

    def _normalize_relacion_dispositivos(self, df):
        colmap = self._resolve_relacion_dispositivos_columns(df.columns.tolist())
        out = pd.DataFrame()
        out["FECHA"] = df[colmap["fecha"]].map(self._format_date)
        out["CC"] = df[colmap["cc"]].map(self._normalize_id)
        out["NOMBRE"] = df[colmap["nombre"]].map(self._normalize_name)
        out["EPS"] = df[colmap["eps"]].map(self._safe_str).str.upper().str.strip()
        out["DISPOSITIVO"] = df[colmap["dispositivo"]].map(self._safe_str).str.upper().str.strip()
        out["CASA DISPOSITIVO"] = df[colmap["casa"]].map(self._safe_str).str.upper().str.strip()
        out["COLUMNA AUXILIAR"] = out["CC"] + out["FECHA"]
        out["ES_PARTICULAR"] = out["EPS"].str.contains("PARTICULAR", na=False)

        aux_to_proc = (
            self.df_sheet2[self.df_sheet2["CODIGO_CUPS"].isin(self.DEVICE_VALUE_MAP.keys())]
            .drop_duplicates(subset=["COLUMNA AUXILIAR"], keep="first")
            .set_index("COLUMNA AUXILIAR")["CODIGO_CUPS"]
            .to_dict()
        )
        out["CODIGO PRE"] = out["COLUMNA AUXILIAR"].map(aux_to_proc)
        out = out[(out["CC"] != "") & (out["FECHA"] != "")].copy()
        out = out.drop_duplicates(subset=["COLUMNA AUXILIAR"], keep="first").reset_index(drop=True)
        return out

    def _build_particulares_consulta(self, df):
        if df is None or df.empty:
            return pd.DataFrame(columns=["FECHA", "CC", "NOMBRE", "EPS", "CONSULTAS"])
        return df[["FECHA", "CC", "NOMBRE", "EPS", "CONSULTAS"]].copy()

    def _build_particulares_dispositivos(self, df):
        if df is None or df.empty:
            return pd.DataFrame(columns=["FECHA", "CC", "NOMBRE", "EPS", "DISPOSITIVO", "CASA DISPOSITIVO"])
        return df[["FECHA", "CC", "NOMBRE", "EPS", "DISPOSITIVO", "CASA DISPOSITIVO"]].copy()

    def _format_pre_sheet(self, df, tipo=None):
        if df is None or df.empty:
            return pd.DataFrame()

        df = df.copy()

        fecha_serv_col = self.colmap_main["fecha_servicio"]
        id_col = self.colmap_main["identificacion"]
        nombre_col = self.colmap_main["nombre"]
        contrato_col = self.colmap_main.get("contrato")
        proc_code_col = self.colmap_main["codigo_procedimiento"]
        proc_col = self.colmap_main["procedimiento"]
        saldo_col = self.colmap_main["saldo"]

        out = pd.DataFrame()

        out["FECHA"] = df[fecha_serv_col].map(self._format_date)
        out["CC"] = df[id_col].map(self._normalize_id)
        out["NOMBRE"] = df[nombre_col].map(self._normalize_name)

        if contrato_col and contrato_col in df.columns:
            out["EPS"] = df[contrato_col].map(self._safe_str).str.upper().str.strip()
        else:
            out["EPS"] = ""

        out["CODIGO PROCEDIMIENTO"] = df[proc_code_col]
        out["PROCEDIMIENTO"] = df[proc_col]
        out["COLUMNA AUXILIAR"] = df["COLUMNA AUXILIAR"]
        out["PREAUTORIZACION"] = "PREAUTORIZACION"
        out["RELACION MEDICO"] = df["RELACION MEDICO"]
        out["VALOR"] = pd.to_numeric(df[saldo_col], errors="coerce").fillna(0)

        if tipo == "consulta":
            out["CONSULTAS"] = "CONSULTAS"
            out = out[
                [
                    "FECHA",
                    "CC",
                    "NOMBRE",
                    "EPS",
                    "CODIGO PROCEDIMIENTO",
                    "PROCEDIMIENTO",
                    "COLUMNA AUXILIAR",
                    "PREAUTORIZACION",
                    "RELACION MEDICO",
                    "CONSULTAS",
                    "VALOR",
                ]
            ]

        elif tipo == "dispositivo":
            if "CASA DISPOSITIVO" in df.columns:
                out["DISPOSITIVO"] = df["CASA DISPOSITIVO"]
            else:
                out["DISPOSITIVO"] = ""

            out = out[
                [
                    "FECHA",
                    "CC",
                    "NOMBRE",
                    "EPS",
                    "CODIGO PROCEDIMIENTO",
                    "PROCEDIMIENTO",
                    "COLUMNA AUXILIAR",
                    "PREAUTORIZACION",
                    "RELACION MEDICO",
                    "DISPOSITIVO",
                    "VALOR",
                ]
            ]

        return out

    def _sheet2_export_view(self):
        if self.df_sheet2 is None or self.df_sheet2.empty:
            return pd.DataFrame()

        cols_ocultar = {
            "CC",
            "FECHA_FMT",
            "COLUMNA AUXILIAR",
            "CODIGO_CUPS",
            "NOMBRE_NORMALIZADO",
            "EPS_SHEET2",
        }

        cols = [c for c in self.df_sheet2.columns if c not in cols_ocultar and not str(c).startswith("_")]
        return self.df_sheet2[cols].copy()

    def _add_resumen_consulta(self, ws):
        rel_total = len(self.df_relacion_consulta)
        pre_total = len(self.df_out_consulta[
            self.df_out_consulta["PREAUTORIZACION"] == "PREAUTORIZACION"
        ])
        part_total = len(self.df_out_consulta[
            self.df_out_consulta["EPS"].astype(str).str.contains("PARTICULAR", na=False)
        ])
        dif_total = rel_total - pre_total - part_total

        total_valor = pd.to_numeric(
            self.df_out_consulta["VALOR"], errors="coerce"
        ).fillna(0).sum()

        start_row = ws.max_row + 3

        ws.cell(start_row, 2, "RELACION MEDICO")
        ws.cell(start_row, 5, rel_total)

        ws.cell(start_row + 1, 2, "PREAUTORIZACION")
        ws.cell(start_row + 1, 5, pre_total)

        ws.cell(start_row + 2, 2, "PARTICULARES")
        ws.cell(start_row + 2, 5, part_total)

        ws.cell(start_row + 3, 2, "DIF")
        ws.cell(start_row + 3, 5, dif_total)

        ws.cell(start_row, 8, "TOTAL")
        ws.cell(start_row, 9, total_valor)

        self._style_resumen_box(ws, start_row, 2, 5)
        self._style_total_box(ws, start_row, 8, 9)

    def _add_resumen_dispositivos(self, ws):
        rel_total = len(self.df_relacion_dispositivos)
        pre_total = len(self.df_out_dispositivos[
            self.df_out_dispositivos["PREAUTORIZACION"] == "PREAUTORIZACION"
        ])
        part_total = len(self.df_out_dispositivos[
            self.df_out_dispositivos["EPS"].astype(str).str.contains("PARTICULAR", na=False)
        ])
        dif_total = rel_total - pre_total - part_total

        total_valor = pd.to_numeric(
            self.df_out_dispositivos["VALOR"], errors="coerce"
        ).fillna(0).sum()

        start_row = ws.max_row + 3

        ws.cell(start_row, 2, "RELACION MEDICO")
        ws.cell(start_row, 5, rel_total)

        ws.cell(start_row + 1, 2, "PREAUTORIZACION")
        ws.cell(start_row + 1, 5, pre_total)

        ws.cell(start_row + 2, 2, "PARTICULARES")
        ws.cell(start_row + 2, 5, part_total)

        ws.cell(start_row + 3, 2, "DIF")
        ws.cell(start_row + 3, 5, dif_total)

        ws.cell(start_row, 8, "TOTAL")
        ws.cell(start_row, 9, total_valor)

        self._style_resumen_box(ws, start_row, 2, 5)
        self._style_total_box(ws, start_row, 8, 9)

    def _add_total_pedir_fact(self, ws):
        total_valor = pd.to_numeric(
            self.df_total["VALOR"], errors="coerce"
        ).fillna(0).sum()

        start_row = ws.max_row + 2

        ws.cell(start_row, 5, "TOTAL PEDIR FACT")
        ws.cell(start_row, 6, total_valor)

        self._style_total_box(ws, start_row, 5, 6)

    def _style_resumen_box(self, ws, start_row, label_col, value_col):
        thin = Side(style="thin", color="000000")
        red_font = Font(color="FF0000", bold=False)
        normal_font = Font(bold=False)

        for r in range(start_row, start_row + 4):
            for c in range(label_col, value_col + 1):
                cell = ws.cell(r, c)
                cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)

        ws.cell(start_row + 3, label_col).font = red_font
        ws.cell(start_row + 3, value_col).font = red_font

        for r in range(start_row, start_row + 3):
            ws.cell(r, label_col).font = normal_font
            ws.cell(r, value_col).font = normal_font

    def _style_total_box(self, ws, row, label_col, value_col):
        thin = Side(style="thin", color="000000")
        red_font = Font(color="FF0000", bold=True)

        for c in range(label_col, value_col + 1):
            cell = ws.cell(row, c)
            cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
            cell.font = red_font

    def _find_main_header_row(self, raw):
        for idx in range(min(20, len(raw))):
            txt = " | ".join(self._clean_col_name(v).upper() for v in raw.iloc[idx].tolist())
            if "IDENTIFICACION PACIENTE" in txt and "CODIGO PROCEDIMIENTO" in txt:
                return idx
        return 0

    def _find_relacion_header_row(self, raw):
        for idx in range(min(20, len(raw))):
            txt = " | ".join(self._clean_col_name(v).upper() for v in raw.iloc[idx].tolist())
            if "FECHA" in txt and "CC" in txt:
                return idx
        return 0

    def _resolve_main_columns(self, columns):
        aliases = {
            "factura": ["NO FAC", "FACTURA"],
            "identificacion": ["IDENTIFICACION PACIENTE"],
            "nombre": ["NOMBRE PACIENTE"],
            "codigo_procedimiento": ["CODIGO PROCEDIMIENTO"],
            "procedimiento": ["PROCEDIMIENTO"],
            "fecha_servicio": ["FECHA DEL SERVICIO"],
            "saldo": ["SALDO", "VLR. A AUTORIZAR"],
            "estado": ["ESTADO"],
            "tip_id": ["TIP.ID. PACIENTE"],
            "contrato": ["CONTRATO"],
        }
        out = {}
        for key, opts in aliases.items():
            col = self._find_matching_column(columns, opts)
            if not col and key in {"factura", "identificacion", "nombre", "codigo_procedimiento", "fecha_servicio", "saldo"}:
                raise ValueError(f"No se encontró la columna requerida '{key}' en Sheet0.")
            out[key] = col
        return out

    def _resolve_relacion_consulta_columns(self, columns):
        return {
            "fecha": self._required_col(columns, ["FECHA"]),
            "cc": self._required_col(columns, ["CC", "CEDULA", "CÉDULA", "DOCUMENTO"]),
            "nombre": self._required_col(columns, ["NOMBRE"]),
            "eps": self._required_col(columns, ["EPS"]),
        }

    def _resolve_relacion_dispositivos_columns(self, columns):
        return {
            "fecha": self._required_col(columns, ["FECHA"]),
            "cc": self._required_col(columns, ["CC", "CEDULA", "CÉDULA", "DOCUMENTO"]),
            "nombre": self._required_col(columns, ["NOMBRE"]),
            "eps": self._required_col(columns, ["EPS"]),
            "dispositivo": self._required_col(columns, ["DISPOSITIVO"]),
            "casa": self._required_col(columns, ["CASA DISPOSITIVO", "CASA"]),
        }

    def _required_col(self, columns, aliases):
        col = self._find_matching_column(columns, aliases)
        if not col:
            raise ValueError(f"No se encontró ninguna de las columnas requeridas: {aliases}")
        return col

    def _find_matching_column(self, columns, aliases):
        normalized = {self._clean_col_name(c).upper(): c for c in columns}
        for alias in aliases:
            alias_u = self._clean_col_name(alias).upper()
            for norm, original in normalized.items():
                if norm == alias_u or alias_u in norm:
                    return original
        return None

    def _find_sheet_name(self, sheet_names, includes):
        for s in sheet_names:
            name = self._safe_str(s).lower()
            if all(k.lower() in name for k in includes):
                return s
        return None

    def _find_companion_relacion_file(self):
        folder = os.path.dirname(os.path.abspath(self.input_path)) or "."
        for fname in os.listdir(folder):
            low = fname.lower()
            if fname == os.path.basename(self.input_path):
                continue
            if low.endswith((".xlsx", ".xlsm", ".xls")) and ("actividades" in low or "relacion" in low):
                return os.path.join(folder, fname)
        return None

    def _infer_period(self):
        sample = pd.concat([
            self.df_relacion_consulta[["FECHA"]].head(10),
            self.df_relacion_dispositivos[["FECHA"]].head(10),
        ], ignore_index=True)
        dates = pd.to_datetime(sample["FECHA"], dayfirst=True, errors="coerce").dropna()
        if not dates.empty:
            self.month = int(dates.iloc[0].month)
            self.year = int(dates.iloc[0].year)
        else:
            now = datetime.now()
            self.month = now.month
            self.year = now.year

    def _normalize_name(self, value):
        txt = self._safe_str(value).upper()
        return re.sub(r"\s+", " ", txt).strip()

    def _normalize_code(self, value):
        txt = self._safe_str(value)
        txt = txt.replace(".0", "")
        return re.sub(r"\D", "", txt)

    def _format_date(self, value):
        dt = pd.to_datetime(value, errors="coerce", dayfirst=True)
        if pd.isna(dt):
            return ""
        return dt.strftime("%d/%m/%Y")

    def _clean_col_name(self, value):
        if pd.isna(value):
            return ""
        return re.sub(r"\s+", " ", str(value)).strip()

    def _get_working_base_excluding(self, dfs):
        work = self.df_main.copy()
        ids = set()
        for df in dfs:
            if df is not None and not df.empty and "_source_row_id" in df.columns:
                ids.update(df["_source_row_id"].tolist())
        return work[~work["_source_row_id"].isin(ids)].copy()

    def _clean(self, df):
        if df is None or df.empty:
            return pd.DataFrame()
        return df[[c for c in df.columns if not str(c).startswith("_")]]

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