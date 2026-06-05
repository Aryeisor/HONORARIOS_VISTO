import re
from datetime import datetime
from decimal import Decimal, ROUND_HALF_UP
from typing import Dict, List, Optional, Tuple

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from honorarios_app.specialties.base_vistos import BaseVistos


class UrologyVistos(BaseVistos):
    """
    Automatización para Urology.
    """

    SHEET_MAIN = "sheet(2)"
    SHEET_DUPLICADOS = "DUPLICADOS"
    SHEET_ANULADOS = "ANULADOS"
    SHEET_PRE_UROLOGY = "PRE UROLOGY"
    SHEET_TARIFARIO = "UROLOGY CENTER TARIFARIO"
    SHEET_HOSVI = "HOSVIREPORT"
    SHEET_COMPROBANTE = "COMPROBANTE"
    SHEET_CIRUGIA = "CIRUGIA"
    SHEET_PRE_CIRUGIA = "PRE CIRUGIA"
    SHEET_INTERCONSULTA = "INTERCONSULTA"
    SHEET_PRE_INTER = "PRE INTERCONSULTAS"
    SHEET_SEGUIMIENTO = "SEGUIMIENTO"
    SHEET_PRE_SEG = "PRE SEGUIMIENTO"
    SHEET_CONSULTA = "CONSULTA EXTERNA"
    SHEET_PRE_CONS = "PRE CONSULTA EXTERNA"
    SHEET_PENDIENTES = "PENDIENTES X FACT"
    SHEET_TOTAL = "TOTAL"

    EQUIPO_AUTORIZADO = "URETEROSCOPIO SEMIRIGIDO"

    PROC_INTERCONSULTA = ["890494"]
    PROC_SEGUIMIENTO = ["890602"]
    PROC_CONSULTA = ["890294", "890394"]

    MAX_SCAN_COLS = 25
    MAX_SCAN_HEADER_ROWS = 20
    MAX_EMPTY_ROWS_BREAK = 40

    def __init__(self, input_path, output_path, progress_cb=None):
        super().__init__(input_path, output_path, progress_cb)

        self.sheet_main_name: Optional[str] = None
        self.sheet_tarifario_name: Optional[str] = None
        self.sheet_hosvi_name: Optional[str] = None

        self.month: Optional[int] = None
        self.year: Optional[int] = None

        self.df_tarifario = pd.DataFrame()
        self.df_hosvi = pd.DataFrame()
        self.df_comprobante = pd.DataFrame()

        self.df_rel_interconsulta = pd.DataFrame()
        self.df_rel_seguimiento = pd.DataFrame()
        self.df_rel_consulta = pd.DataFrame()
        self.df_rel_cirugia = pd.DataFrame()

        self.df_pre_inter = pd.DataFrame()
        self.df_pre_seg = pd.DataFrame()
        self.df_pre_cons = pd.DataFrame()
        self.df_pre_cirugia = pd.DataFrame()

        self.df_out_interconsulta = pd.DataFrame()
        self.df_out_seguimiento = pd.DataFrame()
        self.df_out_consulta = pd.DataFrame()
        self.df_out_cirugia = pd.DataFrame()

        self.df_total = pd.DataFrame()
        self.cirugia_totals: Dict[str, float] = {}

        self.tarifario_proc_map: Dict[str, float] = {}
        self.tarifario_coosalud_map: Dict[str, float] = {}   # NUEVA REGLA COOSALUD
        self.tarifario_equipo_map: Dict[str, float] = {}

        self.wb = None

    def process(self):
        self._log("Iniciando procesamiento Urology...")
        self.load_data()
        self.process_sin_nombre()
        self.process_anulados()
        self.process_duplicados()
        self.build_sheet2()
        self._infer_period_from_pre_urology()
        self.parse_relacion_medico()
        self.build_pre()
        self.build_pendientes()
        self.build_observacion()
        self.export()
        self._log("Proceso Urology finalizado correctamente.")

    # =========================================================
    # CARGA
    # =========================================================

    def load_data(self):
        self._log("Cargando archivo Excel...")
        xls = pd.ExcelFile(self.input_path)
        sheet_names = xls.sheet_names
        upper_map = {self._safe_str(s).upper(): s for s in sheet_names}

        posibles_main = ["SHEET0", "SHEET(0)", "SHEET(2)"]
        self.sheet_main_name = None
        for name in posibles_main:
            if name in upper_map:
                self.sheet_main_name = upper_map[name]
                break

        self.sheet_tarifario_name = upper_map.get(self.SHEET_TARIFARIO.upper())
        self.sheet_hosvi_name = upper_map.get(self.SHEET_HOSVI.upper())

        required_other = {
            "UROLOGY CENTER TARIFARIO": self.sheet_tarifario_name,
            "HOSVIREPORT": self.sheet_hosvi_name,
            "CIRUGIA": upper_map.get(self.SHEET_CIRUGIA.upper()),
            "INTERCONSULTA": upper_map.get(self.SHEET_INTERCONSULTA.upper()),
            "SEGUIMIENTO": upper_map.get(self.SHEET_SEGUIMIENTO.upper()),
            "CONSULTA EXTERNA": upper_map.get(self.SHEET_CONSULTA.upper()),
            "TOTAL": upper_map.get(self.SHEET_TOTAL.upper()),
        }

        missing = []
        if not self.sheet_main_name:
            missing.append("Sheet0")
        for original_name, resolved in required_other.items():
            if not resolved:
                missing.append(original_name)

        if missing:
            raise ValueError(
                "Faltan hojas obligatorias para Urology: " + ", ".join(missing)
            )

        raw_main = pd.read_excel(self.input_path, sheet_name=self.sheet_main_name, header=None)
        main_header_idx = self._find_main_header_row(raw_main)
        if main_header_idx is None:
            raise ValueError(
                f"No se pudo identificar el encabezado de la hoja principal '{self.sheet_main_name}'."
            )

        self.df_main = pd.read_excel(self.input_path, sheet_name=self.sheet_main_name, header=main_header_idx)
        self.df_main.columns = [self._clean_col_name(c) for c in self.df_main.columns]
        self.df_main = self.df_main.dropna(how="all").reset_index(drop=True)
        self.df_main["_source_row_id"] = range(len(self.df_main))
        self.colmap_main = self._resolve_main_columns(self.df_main.columns.tolist())

        self.df_tarifario = pd.read_excel(self.input_path, sheet_name=self.sheet_tarifario_name, header=None)
        self._parse_tarifario()

        self.df_hosvi = pd.read_excel(self.input_path, sheet_name=self.sheet_hosvi_name, header=0)
        self.df_hosvi.columns = [self._clean_col_name(c) for c in self.df_hosvi.columns]
        self.df_hosvi = self.df_hosvi.dropna(how="all").reset_index(drop=True)

        self.wb = load_workbook(self.input_path, data_only=False)

        self._infer_period_from_book(sheet_names)
        self._log(
            f"Hoja principal: {self.sheet_main_name} | Tarifario: {self.sheet_tarifario_name} | HOSVIREPORT: {self.sheet_hosvi_name}"
        )

    def _find_main_header_row(self, raw: pd.DataFrame) -> Optional[int]:
        for idx in range(min(40, len(raw))):
            row_txt = " | ".join(self._clean_col_name(v).upper() for v in raw.iloc[idx].tolist())
            if (
                ("NO FAC" in row_txt or "FACTURA" in row_txt)
                and "IDENTIFICACION PACIENTE" in row_txt
                and "NOMBRE PACIENTE" in row_txt
                and "PROCEDIMIENTO" in row_txt
            ):
                return idx
        return None

    def _clean_col_name(self, value) -> str:
        txt = self._safe_str(value)
        txt = re.sub(r"\s+", " ", txt)
        return txt.strip()

    def _resolve_main_columns(self, columns: List[str]) -> Dict[str, str]:
        aliases = {
            "factura": ["NO FAC", "FACTURA"],
            "identificacion": ["IDENTIFICACION PACIENTE"],
            "nombre": ["NOMBRE PACIENTE"],
            "codigo_procedimiento": ["CODIGO PROCEDIMIENTO", "CUPS", "CODIGO", "COD_PROCED"],
            "procedimiento": ["PROCEDIMIENTO", "DESCRIPCION DEL PROCEDIMIENTO"],
            "fecha_servicio": ["FECHA DEL SERVICIO", "FECHA_SERVICIO", "FECHA PROCED"],
            "saldo": ["SALDO", "VLR. A AUTORIZAR", "VALOR"],
            "contrato": ["CONTRATO"],
            "fecha_factura": ["FECHA"],
            "estado": ["ESTADO"],
            "fuente": ["FUENTE INFORMACIÓN", "FUENTE INFORMACION"],
            "tip_id": ["TIP.ID. PACIENTE"],
            "no_doc": ["NO. DOC"],
            "movimiento": ["NO. MOVIMIENTO"],
            "sede": ["SEDE"],
        }

        resolved: Dict[str, str] = {}
        for key, alias_list in aliases.items():
            col = self._find_matching_column(columns, alias_list)
            if not col and key in {
                "factura", "identificacion", "nombre",
                "codigo_procedimiento", "procedimiento",
                "fecha_servicio", "saldo"
            }:
                raise ValueError(f"No se encontró la columna requerida '{key}' en la hoja principal.")
            resolved[key] = col
        return resolved

    def _find_matching_column(self, columns: List[str], aliases: List[str]) -> Optional[str]:
        cleaned = {self._clean_col_name(c).upper(): c for c in columns}
        for alias in aliases:
            alias_u = self._clean_col_name(alias).upper()
            for norm, original in cleaned.items():
                if alias_u == norm:
                    return original
        for alias in aliases:
            alias_u = self._clean_col_name(alias).upper()
            for norm, original in cleaned.items():
                if alias_u in norm:
                    return original
        return None

    def _parse_tarifario(self):

        proc_map: Dict[str,float] = {}
        coosalud_map: Dict[str,float] = {}

        raw = self.df_tarifario.copy()

        for _, row in raw.iterrows():

            # ==================================================
            # TARIFARIO NORMAL
            # ==================================================

            code = self._normalize_code(
                row.iloc[4] if len(row)>4 else None
            )

            proc_val = self._to_number(
                row.iloc[7] if len(row)>7 else None
            )

            if code and proc_val > 0:
                proc_map[code] = proc_val


            # ==================================================
            # NUEVA REGLA COOSALUD
            # TABLA DERECHA:
            # NUEVA CONTRAOFERTA PARA UROLOGY CENTER
            # ==================================================

            coosalud_code = self._normalize_code(
                row.iloc[9] if len(row)>9 else None
            )

            coosalud_value = self._to_number(
                row.iloc[11] if len(row)>11 else None
            )

            if coosalud_code and coosalud_value > 0:
                coosalud_map[coosalud_code] = coosalud_value


        # ==================================================
        # EQUIPOS
        # ==================================================

        equipo_map = {
            self.EQUIPO_AUTORIZADO: 500000
        }

        self.tarifario_proc_map = proc_map
        self.tarifario_coosalud_map = coosalud_map
        self.tarifario_equipo_map = equipo_map

    def _infer_period_from_book(self, sheet_names: List[str]):
        joined = " ".join(self._safe_str(s).upper() for s in sheet_names)
        month_map = {
            "ENERO": 1, "FEBRERO": 2, "MARZO": 3, "ABRIL": 4,
            "MAYO": 5, "JUNIO": 6, "JULIO": 7, "AGOSTO": 8,
            "SEPTIEMBRE": 9, "SETIEMBRE": 9, "OCTUBRE": 10,
            "NOVIEMBRE": 11, "DICIEMBRE": 12,
        }
        self.month = next((v for k, v in month_map.items() if k in joined), datetime.now().month)
        year_match = re.search(r"20\d{2}", joined)
        self.year = int(year_match.group()) if year_match else datetime.now().year

    def _infer_period_from_pre_urology(self):
        if self.df_sheet2 is None or self.df_sheet2.empty:
            return

        fecha_col = self.colmap_main.get("fecha_servicio")
        if not fecha_col or fecha_col not in self.df_sheet2.columns:
            return

        fechas = pd.to_datetime(self.df_sheet2[fecha_col], errors="coerce").dropna()
        if fechas.empty:
            return

        fecha_ref = fechas.min()
        self.month = int(fecha_ref.month)
        self.year = int(fecha_ref.year)

    # =========================================================
    # DEPURACIÓN BASE
    # =========================================================

    def process_sin_nombre(self):
        id_col = self.colmap_main["identificacion"]
        nom_col = self.colmap_main["nombre"]
        mask = (
            self.df_main[id_col].isna()
            | (self.df_main[id_col].astype(str).str.strip() == "")
            | self.df_main[nom_col].isna()
            | (self.df_main[nom_col].astype(str).str.strip() == "")
        )
        self.df_sin_nombre = self.df_main.loc[mask].copy()

    def process_anulados(self):
        self._log("Construyendo hoja ANULADOS...")
        base = self._get_working_base_excluding([self.df_sin_nombre]).copy()
        if base.empty:
            self.df_anulados = pd.DataFrame(columns=self.df_main.columns)
            return

        fac = self.colmap_main["factura"]
        doc = self.colmap_main["identificacion"]
        proc = self.colmap_main["codigo_procedimiento"]
        fecha = self.colmap_main["fecha_servicio"]
        saldo = self.colmap_main["saldo"]

        tmp = base.copy()
        tmp["_key"] = (
            tmp[fac].apply(self._normalize_invoice)
            + "|"
            + tmp[doc].apply(self._normalize_id)
            + "|"
            + tmp[proc].apply(self._normalize_code)
            + "|"
            + pd.to_datetime(tmp[fecha], errors="coerce").dt.strftime("%Y-%m-%d").fillna("")
        )
        tmp["_saldo_num"] = pd.to_numeric(tmp[saldo], errors="coerce").fillna(0)

        grp = tmp.groupby("_key")["_saldo_num"].agg(total="sum", min_val="min", max_val="max", count="count")
        anul_keys = grp[
            (grp["count"] >= 2)
            & (grp["total"].round(2) == 0)
            & (grp["min_val"] < 0)
            & (grp["max_val"] > 0)
        ].index
        self.df_anulados = tmp[tmp["_key"].isin(anul_keys)].copy().drop(
            columns=["_key", "_saldo_num"], errors="ignore"
        )

    def process_duplicados(self):
        self._log("Construyendo hoja DUPLICADOS...")
        base = self._get_working_base_excluding([self.df_sin_nombre, self.df_anulados]).copy()
        if base.empty:
            self.df_duplicados = pd.DataFrame(columns=self.df_main.columns)
            return

        fac = self.colmap_main["factura"]
        doc = self.colmap_main["identificacion"]
        proc = self.colmap_main["codigo_procedimiento"]
        proc_desc = self.colmap_main["procedimiento"]
        fecha = self.colmap_main["fecha_servicio"]
        saldo = self.colmap_main["saldo"]

        tmp = base.copy()
        tmp["_fac"] = tmp[fac].apply(self._normalize_invoice)
        tmp["_doc"] = tmp[doc].apply(self._normalize_id)
        tmp["_proc"] = tmp[proc].apply(self._normalize_code)
        tmp["_proc_desc_norm"] = tmp[proc_desc].apply(self._normalize_name)
        tmp["_fecha"] = pd.to_datetime(tmp[fecha], errors="coerce").dt.normalize()
        tmp["_valor"] = pd.to_numeric(tmp[saldo], errors="coerce").fillna(0)
        tmp["_dup_same_day_allowed"] = tmp.apply(
            lambda r: self._is_same_day_duplicate_candidate(
                r.get("_proc"), r.get("_proc_desc_norm")
            ),
            axis=1,
        )

        tmp_exact = tmp.sort_values(["_fac", "_doc", "_proc", "_fecha", "_valor"], ascending=True)
        dup_exact_mask = tmp_exact.duplicated(["_fac", "_doc", "_proc", "_fecha"], keep="first")
        keep_exact = tmp_exact.loc[~dup_exact_mask].copy()
        dup_exact = tmp_exact.loc[dup_exact_mask].copy()

        day_candidates = keep_exact.loc[keep_exact["_dup_same_day_allowed"]].copy()
        tmp_day = day_candidates.sort_values(["_doc", "_fecha", "_valor"], ascending=True)
        keep_idx = tmp_day.groupby(["_doc", "_fecha"], dropna=False).head(1).index
        dup_day = tmp_day.drop(index=keep_idx).copy()

        self.df_duplicados = pd.concat([dup_exact, dup_day], ignore_index=True)
        self.df_duplicados = self.df_duplicados.drop(
            columns=[
                "_fac", "_doc", "_proc", "_proc_desc_norm",
                "_fecha", "_valor", "_dup_same_day_allowed"
            ],
            errors="ignore",
        )

    def build_sheet2(self):
        self._log("Construyendo hoja sheet(2)...")
        self.df_sheet2 = self._get_working_base_excluding(
            [self.df_sin_nombre, self.df_anulados, self.df_duplicados]
        )

    def _get_working_base_excluding(self, dfs: List[Optional[pd.DataFrame]]) -> pd.DataFrame:
        exclude_ids = set()
        for df in dfs:
            if df is None or df.empty:
                continue
            if "_source_row_id" in df.columns:
                exclude_ids.update(df["_source_row_id"].dropna().tolist())
        return self.df_main.loc[~self.df_main["_source_row_id"].isin(exclude_ids)].copy()

    def _is_same_day_duplicate_candidate(self, proc_code: str, proc_desc: str = "") -> bool:
        code = self._normalize_code(proc_code)
        desc = self._normalize_name(proc_desc)
        consulta_codes = set(self.PROC_INTERCONSULTA + self.PROC_SEGUIMIENTO + self.PROC_CONSULTA)
        consulta_codes = {self._normalize_code(x) for x in consulta_codes}
        if code in consulta_codes:
            return True
        keywords = ["INTERCONSULTA", "CONSULTA", "SEGUIMIENTO", "CUIDADO"]
        return any(word in desc for word in keywords)

    # =========================================================
    # PARSING RELACIONES
    # =========================================================

    def parse_relacion_medico(self):
        self._log("Parseando hojas de relación del médico...")
        self.df_rel_interconsulta = self._parse_rel_sheet(self.SHEET_INTERCONSULTA, relation_type="interconsulta")
        self.df_rel_seguimiento = self._parse_rel_sheet(self.SHEET_SEGUIMIENTO, relation_type="seguimiento")
        self.df_rel_consulta = self._parse_rel_sheet(self.SHEET_CONSULTA, relation_type="consulta")
        self.df_rel_cirugia = self._parse_rel_sheet(self.SHEET_CIRUGIA, relation_type="cirugia")
        self.df_comprobante = self._build_comprobante()

    def _parse_rel_sheet(self, sheet_name: str, relation_type: str) -> pd.DataFrame:
        if self.wb is None:
            raise ValueError("El workbook no fue cargado. Ejecute load_data() antes de parsear hojas.")

        if sheet_name not in self.wb.sheetnames:
            raise ValueError(f"No se encontró la hoja obligatoria {sheet_name}.")

        ws = self.wb[sheet_name]

        if relation_type == "consulta":
            required_headers = ["DOCUMENTO", "PACIENTE", "FECHA"]
        else:
            required_headers = ["FECHA", "IDENTIFICACION"]

        header_row = self._find_header_row_ws(ws, required=required_headers)
        if header_row is None:
            return pd.DataFrame()

        max_cols = self.MAX_SCAN_COLS
        headers = [
            self._clean_col_name(ws.cell(header_row, c).value)
            for c in range(1, max_cols + 1)
        ]
        header_index = {h.upper(): i + 1 for i, h in enumerate(headers) if h}

        rows = []
        empty_streak = 0

        for r in range(header_row + 1, header_row + 5000):
            first_vals = [ws.cell(r, c).value for c in range(1, min(max_cols, 4) + 1)]

            if all(v in (None, "") for v in first_vals):
                empty_streak += 1
                if empty_streak >= self.MAX_EMPTY_ROWS_BREAK:
                    break
                continue
            else:
                empty_streak = 0

            if relation_type == "consulta":
                fecha_val = self._cell_by_alias(ws, r, header_index, ["FECHA_ESTADO", "FECHA"])
                doc_val = self._cell_by_alias(ws, r, header_index, ["DOCUMENTO", "CEDULA", "IDENTIFICACION"])
                nombre = self._cell_by_alias(ws, r, header_index, ["PACIENTE", "NOMBRE"])
                eps = ""
                especialista = self._cell_by_alias(ws, r, header_index, ["PROFESIONAL", "ESPECIALISTA"])
                valor = self._to_number(
                    self._cell_by_alias(ws, r, header_index, ["VALOR", "VALOR PROCEDIMIENTO"])
                )
                codigo_rel = self._cell_by_alias(ws, r, header_index, ["CODIGO", "CUPS"])
                proc_rel = self._cell_by_alias(ws, r, header_index, ["PROCEDIMIENTO"])
                preauth = self._safe_str(
                    self._cell_by_alias(ws, r, header_index, ["PREAUTORIZACION"])
                )
            else:
                fecha_val = self._cell_by_alias(ws, r, header_index, ["FECHA"])
                doc_val = self._cell_by_alias(ws, r, header_index, ["IDENTIFICACION", "CEDULA"])
                nombre = self._cell_by_alias(ws, r, header_index, ["NOMBRE"])
                eps = self._cell_by_alias(ws, r, header_index, ["EPS"])
                especialista = self._cell_by_alias(ws, r, header_index, ["ESPECIALISTA"])
                valor = self._to_number(
                    self._cell_by_alias(ws, r, header_index, ["VALOR", "VALOR PROCEDIMIENTO"])
                )
                codigo_rel = self._cell_by_alias(ws, r, header_index, ["CODIGO", "CUPS"])
                proc_rel = self._cell_by_alias(ws, r, header_index, ["PROCEDIMIENTO"])
                preauth = self._safe_str(
                    self._cell_by_alias(ws, r, header_index, ["PREAUTORIZACION"])
                )

            if self._safe_str(fecha_val) == "" and self._safe_str(doc_val) == "":
                continue

            if self._safe_str(fecha_val).upper() in {
                "RELACION MEDICO", "PREAUTORIZACION", "DIF", "NO FACTURABLE", "NO COBRADAS"
            }:
                continue

            fecha = pd.to_datetime(fecha_val, errors="coerce", dayfirst=True)
            if pd.isna(fecha):
                continue

            fill_rgb = self._row_fill_rgb(ws, r, max_col=min(max_cols, 8))
            no_cobrada = False
            no_facturable = False

            if relation_type == "interconsulta":
                no_cobrada = fill_rgb == "FFFFF2CC" or valor == 0
                no_facturable = "NO FACTURABLE" in preauth.upper()

            elif relation_type == "seguimiento":
                no_cobrada = valor == 0
                no_facturable = "NO FACTURABLE" in preauth.upper()

            elif relation_type == "consulta":
                no_facturable = "NO FACTURABLE" in preauth.upper()

            record = {
                "FECHA": fecha.normalize(),
                "FECHA_STR": fecha.strftime("%d/%m/%Y"),
                "IDENTIFICACION": self._normalize_id(doc_val),
                "NOMBRE": self._normalize_name(nombre),
                "EPS": self._safe_str(eps),
                "ESPECIALISTA": self._safe_str(especialista),
                "VALOR_RELACION": valor,
                "RELACION MEDICO": "RELACION MEDICO",
                "PREAUTORIZACION_TXT": preauth,
                "NO_COBRADA": no_cobrada,
                "NO_FACTURABLE": no_facturable,
                "TIPO": relation_type,
                "COLUMNA": f"{self._normalize_id(doc_val)}{fecha.strftime('%d/%m/%Y')}",
            }

            if relation_type == "consulta":
                record["CODIGO_REL"] = self._normalize_code(codigo_rel)
                record["PROCEDIMIENTO_REL"] = self._safe_str(proc_rel)

            if relation_type == "cirugia":
                cups_val = self._cell_by_alias(ws, r, header_index, ["CUPS"])
                procedimiento = self._cell_by_alias(ws, r, header_index, ["PROCEDIMIENTO"])
                equipos = self._cell_by_alias(ws, r, header_index, ["EQUIPOS"])
                valor_proc_rel = self._to_number(
                    self._cell_by_alias(ws, r, header_index, ["VALOR PROCEDIMIENTO"])
                )
                valor_equipo_rel = self._to_number(
                    self._cell_by_alias(ws, r, header_index, ["VALOR EQUIPO"])
                )
                valor_total_rel = self._to_number(
                    self._cell_by_alias(ws, r, header_index, ["VALOR TOTAL"])
                )
                record.update(
                    {
                        "CUPS": self._safe_str(cups_val),
                        "PROCEDIMIENTO": self._safe_str(procedimiento),
                        "EQUIPOS": self._safe_str(equipos),
                        "VALOR PROCEDIMIENTO REL": valor_proc_rel,
                        "VALOR EQUIPO REL": valor_equipo_rel,
                        "VALOR TOTAL REL": valor_total_rel if valor_total_rel else (valor_proc_rel + valor_equipo_rel),
                    }
                )

            rows.append(record)

        return pd.DataFrame(rows)

    def _find_header_row_ws(self, ws, required: List[str]) -> Optional[int]:
        max_cols = self.MAX_SCAN_COLS
        for r in range(1, self.MAX_SCAN_HEADER_ROWS + 1):
            values = [
                self._clean_col_name(ws.cell(r, c).value).upper()
                for c in range(1, max_cols + 1)
            ]
            if all(any(req in v for v in values) for req in required):
                return r
        return None

    def _cell_by_alias(self, ws, row: int, header_index: Dict[str, int], aliases: List[str]):
        for alias in aliases:
            alias_u = self._clean_col_name(alias).upper()
            for header, col_idx in header_index.items():
                if alias_u == header or alias_u in header:
                    return ws.cell(row, col_idx).value
        return None

    def _row_fill_rgb(self, ws, row: int, max_col: int = 8) -> str:
        for c in range(1, max_col + 1):
            fill = ws.cell(row, c).fill
            rgb = getattr(fill.fgColor, "rgb", None)
            if rgb and rgb != "00000000":
                return rgb
        return "00000000"

    # =========================================================
    # COMPROBANTE Y PRES
    # =========================================================

    def build_pre(self):
        self._log("Construyendo cruces PRE por tipo...")
        self.df_pre = self._build_pre_urology()
        self.df_pre_inter, inter_match = self._build_pre_from_main(self.df_rel_interconsulta, self.PROC_INTERCONSULTA)
        self.df_pre_seg, seg_match = self._build_pre_from_main(self.df_rel_seguimiento, self.PROC_SEGUIMIENTO)
        self.df_pre_cons, cons_match = self._build_pre_from_main(self.df_rel_consulta, self.PROC_CONSULTA)
        self.df_pre_cirugia, cir_match = self._build_pre_cirugia()

        self.df_out_interconsulta = self._build_out_interconsulta(inter_match)
        self.df_out_seguimiento = self._build_out_seguimiento(seg_match)
        self.df_out_consulta = self._build_out_consulta(cons_match)
        self.df_out_cirugia = self._build_out_cirugia(cir_match)
        self.df_total = self._build_total_sheet()

    def _build_pre_urology(self) -> pd.DataFrame:
        base = self._prepare_main_base(self.df_sheet2)
        if base.empty:
            return pd.DataFrame(columns=base.columns)
        return base.sort_values(
            [self.colmap_main["nombre"], self.colmap_main["fecha_servicio"]]
        ).reset_index(drop=True)

    def _prepare_main_base(self, df: pd.DataFrame) -> pd.DataFrame:
        if df is None or df.empty:
            return pd.DataFrame(columns=self.df_main.columns)
        work = df.copy()
        work["_id_norm"] = work[self.colmap_main["identificacion"]].apply(self._normalize_id)
        work["_fecha_norm"] = pd.to_datetime(
            work[self.colmap_main["fecha_servicio"]], errors="coerce"
        ).dt.normalize()
        work["_proc_code"] = work[self.colmap_main["codigo_procedimiento"]].apply(self._normalize_code)
        work["_proc_text_norm"] = work[self.colmap_main["procedimiento"]].apply(self._normalize_name)
        work["_base_idx"] = range(len(work))
        return work

    def _build_pre_from_main(
            self,
            rel_df: pd.DataFrame,
            allowed_codes: List[str]
    ) -> Tuple[pd.DataFrame,pd.DataFrame]:

        columns=list(self.df_main.columns)+[
            "COLUMNA",
            "PREAUTORIZACION",
            "RELACION MEDICO"
        ]

        if self.df_sheet2 is None or self.df_sheet2.empty:
            return pd.DataFrame(columns=columns),pd.DataFrame()

        base=self._prepare_main_base(
            self.df_sheet2
        )

        base=base[
            base["_proc_code"].isin(
                [
                    self._normalize_code(x)
                    for x in allowed_codes
                ]
            )
        ].copy()

        if base.empty:
            return pd.DataFrame(columns=columns),pd.DataFrame()

        rel=rel_df.copy()

        rel["_id_norm"]=rel["IDENTIFICACION"].apply(
            self._normalize_id
        )

        rel["_fecha_norm"]=pd.to_datetime(
            rel["FECHA"],
            errors="coerce"
        ).dt.normalize()

        rel["_rel_idx"]=range(
            len(rel)
        )

        # ==================================================
        # MATCH SOLO PACIENTES QUE SI APARECEN
        # EN RELACION MEDICO
        # ==================================================

        matched = base.merge(
            rel,
            on=["_id_norm", "_fecha_norm"],
            how="inner",
            suffixes=("_base", "_rel")
        )

        matched["COLUMNA"] = matched.apply(
            lambda r:
            r.get(
                "COLUMNA_rel",
                r.get(
                    "COLUMNA",
                    r.get(
                        self.colmap_main["identificacion"],
                        ""
                    )
                )
            ),
            axis=1
        )

        matched["PREAUTORIZACION"] = "PREAUTORIZACION"

        matched["RELACION MEDICO"] = "RELACION MEDICO"


        # ==================================================
        # PACIENTES CARGADOS
        # PERO NO VISTOS POR EL MEDICO
        # ==================================================

        unmatched = base[
            ~base["_base_idx"].isin(
                matched["_base_idx"]
            )
        ].copy()

        unmatched["COLUMNA"] = unmatched[
            self.colmap_main["identificacion"]
        ]

        unmatched["PREAUTORIZACION"] = "PREAUTORIZACION"

        unmatched["RELACION MEDICO"] = ""


        # ==================================================
        # UNIR TODO
        # ==================================================

        final = pd.concat(
            [matched, unmatched],
            ignore_index=True
        )

        return final, final[
            ["_rel_idx", "_base_idx"]
        ].dropna()

    def _build_comprobante(self) -> pd.DataFrame:
        self._log("Construyendo hoja COMPROBANTE...")
        columns = [
            "DOCUMENTO", "NOMBRE_PACIENTE", "FECHA_ING", "FECHA_EB", "FACTURA", "COD_CONTRATO",
            "COD_PROCED", "PROCEDIMIENTO", "FECHA_PRC", "COD_PAQ", "COD_HONO", "DES_HONO",
            "VR_FACTU", "%_ FACTUR", "VALOR CLINICA", "VALOR SUBTOTAL", "VALOR TOTAL"
        ]
        if self.df_hosvi is None or self.df_hosvi.empty:
            return pd.DataFrame(columns=columns)

        cols = {self._clean_col_name(c).upper(): c for c in self.df_hosvi.columns}

        def col(name, fallback=None):
            for k, v in cols.items():
                if name in k:
                    return v
            return fallback

        doc_col = col("DOCUMENTO")
        nom_col = col("NOMBRE_PACIENTE")
        fi_col = col("FECHA_INGRESO")
        fe_col = col("FECHA_EBRESO") or col("FECHA_EGRESO")
        fac_col = col("FACTURA")
        cont_col = col("COD_CONTRATO")
        proc_col = col("COD_PROCED")
        proc_desc = col("PROCEDIMIENTO")
        fp_col = col("FECHA_PROCED")
        paquete_col = col("COD_PAQUETE")
        cod_hono_col = col("COD_HONORARIO")
        des_hono_col = col("DES_HONORARIO")
        vr_fact_col = col("VR_FACTURADO")
        pct_col = col("%_FACTURADO")
        # NUEVA REGLA COOSALUD
        eps_col = col("EPS")

        df = self.df_hosvi.copy()
        df["_doc"] = df[doc_col].apply(self._normalize_id)
        df["_proc"] = df[proc_col].apply(self._normalize_code)
        df["_fecha_norm"] = pd.to_datetime(df[fp_col], errors="coerce").dt.normalize()

        rows = []
        for _, r in df.iterrows():

            proc_code = r.get("_proc", "")

            # =====================================
            # NUEVA REGLA COOSALUD
            # =====================================

            eps_val = ""

            if eps_col:
                eps_val = r.get(
                    eps_col,
                    ""
                )

            val_clinica = self._get_tarifa_procedimiento(
                proc_code,
                eps_val
            )

            pct = self._to_number(
                r.get(pct_col)
            )

            subtotal = self._round_half_up(
                val_clinica * pct
            )

            rows.append(
                {
                    "DOCUMENTO": r.get("_doc"),
                    "NOMBRE_PACIENTE": self._normalize_name(r.get(nom_col)),
                    "FECHA_ING": self._safe_str(r.get(fi_col))[:10],
                    "FECHA_EB": self._safe_str(r.get(fe_col))[:10],
                    "FACTURA": self._normalize_invoice(r.get(fac_col)),
                    "COD_CONTRATO": self._safe_str(r.get(cont_col)),
                    "COD_PROCED": proc_code,
                    "PROCEDIMIENTO": self._safe_str(r.get(proc_desc)),
                    "FECHA_PRC": self._safe_str(r.get(fp_col))[:10],
                    "COD_PAQ": self._safe_str(r.get(paquete_col)),
                    "COD_HONO": self._safe_str(r.get(cod_hono_col)) or "01",
                    "DES_HONO": self._safe_str(r.get(des_hono_col)) or "CIRUJANO",
                    "VR_FACTU": self._to_number(r.get(vr_fact_col)),
                    "%_ FACTUR": pct,
                    "VALOR CLINICA": val_clinica,
                    "VALOR SUBTOTAL": subtotal,
                    "VALOR TOTAL": 0.0,
                    "_fecha_norm": r.get("_fecha_norm"),
                }
            )

        out = pd.DataFrame(rows)
        if out.empty:
            return pd.DataFrame(columns=columns)

        out["VALOR SUBTOTAL"] = pd.to_numeric(out["VALOR SUBTOTAL"], errors="coerce").fillna(0.0)
        out["VALOR TOTAL"] = pd.to_numeric(out["VALOR TOTAL"], errors="coerce").fillna(0.0)

        out["_group_total"] = out.groupby(["DOCUMENTO", "_fecha_norm"])["VALOR SUBTOTAL"].transform("sum")
        out["_group_last"] = out.groupby(["DOCUMENTO", "_fecha_norm"]).cumcount() == (
            out.groupby(["DOCUMENTO", "_fecha_norm"]).transform("size") - 1
        )
        out.loc[out["_group_last"], "VALOR TOTAL"] = out.loc[out["_group_last"], "_group_total"]
        return out[columns + ["_fecha_norm"]]

    def _build_pre_cirugia(
            self
    ) -> Tuple[pd.DataFrame, pd.DataFrame]:

        columns = list(self.df_main.columns) + [
            "COLUMNA",
            "PREAUTORIZACION",
            "RELACION MEDICO"
        ]

        base = self._prepare_main_base(
            self.df_sheet2
        )

        # ==================================================
        # SOLO PROCEDIMIENTOS QUIRURGICOS
        # ==================================================

        cirugia_codes = set()

        if not self.df_rel_cirugia.empty:

            for cups in self.df_rel_cirugia["CUPS"].dropna():

                for code in self._split_codes(cups):

                    cirugia_codes.add(
                        self._normalize_code(code)
                    )

        base = base[
            base["_proc_code"].isin(
                cirugia_codes
            )
        ].copy()

        if base.empty:
            return pd.DataFrame(
                columns=columns
            ), pd.DataFrame()

        rel = self.df_rel_cirugia.copy()

        rel["_id_norm"] = rel[
            "IDENTIFICACION"
        ].apply(
            self._normalize_id
        )

        rel["_fecha_norm"] = pd.to_datetime(
            rel["FECHA"],
            errors="coerce"
        ).dt.normalize()

        rel["_rel_idx"] = range(
            len(rel)
        )

        # ==================================================
        # PACIENTES CON MATCH
        # ==================================================

        matched = base.merge(
            rel,
            on=["_id_norm", "_fecha_norm"],
            how="inner",
            suffixes=("_base", "_rel")
        )

        matched["COLUMNA"] = matched.apply(
            lambda r:
            r.get(
                "COLUMNA_rel",
                r.get(
                    self.colmap_main["identificacion"],
                    ""
                )
            ),
            axis=1
        )

        matched["PREAUTORIZACION"] = "PREAUTORIZACION"

        matched["RELACION MEDICO"] = "RELACION MEDICO"

        # ==================================================
        # PACIENTES SIN RELACION MEDICO
        # ==================================================

        unmatched = base[
            ~base["_base_idx"].isin(
                matched["_base_idx"]
            )
        ].copy()

        unmatched["COLUMNA"] = unmatched[
            self.colmap_main["identificacion"]
        ]

        unmatched["PREAUTORIZACION"] = "PREAUTORIZACION"

        unmatched["RELACION MEDICO"] = ""

        # ==================================================
        # UNIR TODO
        # ==================================================

        final = pd.concat(
            [matched, unmatched],
            ignore_index=True
        )

        return final, final[
            ["_rel_idx", "_base_idx"]
        ].dropna()

    # =========================================================
    # CRUCE GLOBAL DE VALORACIONES
    # =========================================================

    def _build_global_paid_valoration_map(self) -> Dict[Tuple[str, pd.Timestamp], str]:
        """
        Retorna un mapa global de valoraciones ya reconocidas por (id, fecha)
        entre INTERCONSULTA, SEGUIMIENTO y CONSULTA EXTERNA.
        El valor es el nombre de la hoja donde quedó facturada.
        """
        paid_map: Dict[Tuple[str, pd.Timestamp], str] = {}

        def collect(df: pd.DataFrame, sheet_label: str, id_col: str = "IDENTIFICACION"):
            if df is None or df.empty or "PREAUTORIZACION" not in df.columns:
                return

            work = df.copy()
            work = work[
                work["PREAUTORIZACION"].astype(str).str.upper().eq("PREAUTORIZACION")
            ].copy()

            if work.empty:
                return

            fecha_col = "FECHA"
            if id_col not in work.columns and "CEDULA" in work.columns:
                id_col = "CEDULA"

            work["_paid_id"] = work[id_col].apply(self._normalize_id)
            work["_paid_fecha"] = pd.to_datetime(
                work[fecha_col], errors="coerce", dayfirst=True
            ).dt.normalize()

            for _, r in work.iterrows():
                if r["_paid_id"] and pd.notna(r["_paid_fecha"]):
                    key = (r["_paid_id"], r["_paid_fecha"])
                    if key not in paid_map:
                        paid_map[key] = sheet_label

        collect(self.df_out_interconsulta, "INTERCONSULTA")
        collect(self.df_out_seguimiento, "SEGUIMIENTO")
        collect(self.df_out_consulta, "CONSULTA EXTERNA", id_col="CEDULA")

        return paid_map

    def _apply_cross_valoration_rule(
        self,
        df: pd.DataFrame,
        current_sheet_name: str,
        id_col: str = "IDENTIFICACION",
        fecha_col: str = "FECHA",
        valor_col: str = "VALOR",
    ) -> pd.DataFrame:
        """
        Si una valoración del mismo paciente/fecha ya fue reconocida en otra hoja
        (INTERCONSULTA / SEGUIMIENTO / CONSULTA EXTERNA), esta hoja debe dejarla
        como NO FACTURABLE, con VALOR=0 y mensaje en OBSERVACION.
        """
        if df is None or df.empty:
            return df

        paid_map = self._build_global_paid_valoration_map()
        if not paid_map:
            if "OBSERVACION" not in df.columns:
                df["OBSERVACION"] = ""
            return df

        out = df.copy()

        if "OBSERVACION" not in out.columns:
            out["OBSERVACION"] = ""

        out["_id_cross"] = out[id_col].apply(self._normalize_id)
        out["_fecha_cross"] = pd.to_datetime(
            out[fecha_col], errors="coerce", dayfirst=True
        ).dt.normalize()

        for idx, row in out.iterrows():
            if str(row.get("PREAUTORIZACION", "")).upper() == "PREAUTORIZACION":
                continue

            key = (row["_id_cross"], row["_fecha_cross"])
            paid_in_sheet = paid_map.get(key)

            if not paid_in_sheet:
                continue

            if paid_in_sheet == current_sheet_name:
                continue

            fecha_txt = ""
            if pd.notna(row["_fecha_cross"]):
                fecha_txt = row["_fecha_cross"].strftime("%d/%m/%Y")

            out.at[idx, valor_col] = 0
            out.at[idx, "PREAUTORIZACION"] = "#N/A"
            out.at[idx, "OBSERVACION"] = (
                f"NO FACTURABLE-MISMA FECHA ({fecha_txt}) APARECE FACTURADA EN LA HOJA {paid_in_sheet}"
            )

        out.drop(columns=["_id_cross", "_fecha_cross"], inplace=True, errors="ignore")
        return out

    # =========================================================
    # OUTS
    # =========================================================

    def _build_out_interconsulta(self, match_df: pd.DataFrame) -> pd.DataFrame:
        rel = self.df_rel_interconsulta.copy()
        columns = [
            "FECHA", "NOMBRE", "IDENTIFICACION", "EPS",
            "ESPECIALISTA", "VALOR", "COLUMNA",
            "RELACION MEDICO", "PREAUTORIZACION", "OBSERVACION"
        ]
        if rel.empty:
            return pd.DataFrame(columns=columns)

        matched_rel = set(match_df["_rel_idx"].tolist()) if not match_df.empty else set()

        rel["PREAUTORIZACION"] = rel.index.map(
            lambda i: "PREAUTORIZACION"
            if i in matched_rel and not rel.loc[i, "NO_COBRADA"] and not rel.loc[i, "NO_FACTURABLE"]
            else ("NO FACTURABLE" if rel.loc[i, "NO_FACTURABLE"] else 0 if rel.loc[i, "NO_COBRADA"] else "")
        )

        rel["VALOR"] = rel.apply(
            lambda r: 0 if r["NO_COBRADA"] else r["VALOR_RELACION"],
            axis=1
        )
        rel["OBSERVACION"] = ""

        out = rel[[
            "FECHA_STR", "NOMBRE", "IDENTIFICACION", "EPS",
            "ESPECIALISTA", "VALOR", "COLUMNA",
            "RELACION MEDICO", "PREAUTORIZACION", "OBSERVACION"
        ]].rename(columns={"FECHA_STR": "FECHA"})

        out = self._apply_cross_valoration_rule(
            out,
            current_sheet_name="INTERCONSULTA",
            id_col="IDENTIFICACION",
            fecha_col="FECHA",
            valor_col="VALOR",
        )
        return out

    def _build_out_seguimiento(self, match_df: pd.DataFrame) -> pd.DataFrame:
        return self._build_simple_out(
            self.df_rel_seguimiento,
            match_df,
            current_sheet_name="SEGUIMIENTO",
        )

    def _build_out_consulta(self, match_df: pd.DataFrame) -> pd.DataFrame:
        rel = self.df_rel_consulta.copy()
        columns = [
            "FECHA", "CEDULA", "NOMBRE", "ESPECIALISTA",
            "VALOR", "COLUMNA", "RELACION MEDICO", "PREAUTORIZACION", "OBSERVACION"
        ]
        if rel.empty:
            return pd.DataFrame(columns=columns)

        matched_rel = set(match_df["_rel_idx"].tolist()) if not match_df.empty else set()
        rel["PREAUTORIZACION"] = rel.index.map(
            lambda i: "PREAUTORIZACION" if i in matched_rel and not rel.loc[i, "NO_FACTURABLE"]
            else ("NO FACTURABLE" if rel.loc[i, "NO_FACTURABLE"] else "")
        )
        rel["VALOR"] = rel["VALOR_RELACION"]
        rel["OBSERVACION"] = ""

        out = rel[[
            "FECHA_STR", "IDENTIFICACION", "NOMBRE", "ESPECIALISTA",
            "VALOR", "COLUMNA", "RELACION MEDICO", "PREAUTORIZACION", "OBSERVACION"
        ]].rename(columns={"FECHA_STR": "FECHA", "IDENTIFICACION": "CEDULA"})

        out = self._apply_cross_valoration_rule(
            out,
            current_sheet_name="CONSULTA EXTERNA",
            id_col="CEDULA",
            fecha_col="FECHA",
            valor_col="VALOR",
        )
        return out

    def _build_simple_out(self, rel: pd.DataFrame, match_df: pd.DataFrame, current_sheet_name: str = "") -> pd.DataFrame:
        columns = [
            "FECHA", "NOMBRE", "IDENTIFICACION", "EPS",
            "ESPECIALISTA", "VALOR", "COLUMNA",
            "RELACION MEDICO", "PREAUTORIZACION", "OBSERVACION"
        ]
        if rel.empty:
            return pd.DataFrame(columns=columns)

        matched_rel = set(match_df["_rel_idx"].tolist()) if not match_df.empty else set()
        rel = rel.copy()
        rel["PREAUTORIZACION"] = rel.index.map(
            lambda i: "PREAUTORIZACION" if i in matched_rel and not rel.loc[i, "NO_FACTURABLE"]
            else ("NO FACTURABLE" if rel.loc[i, "NO_FACTURABLE"] else "")
        )
        rel["VALOR"] = rel["VALOR_RELACION"]
        rel["OBSERVACION"] = ""

        out = rel[[
            "FECHA_STR", "NOMBRE", "IDENTIFICACION", "EPS",
            "ESPECIALISTA", "VALOR", "COLUMNA",
            "RELACION MEDICO", "PREAUTORIZACION", "OBSERVACION"
        ]].rename(columns={"FECHA_STR": "FECHA"})

        if current_sheet_name in {"SEGUIMIENTO", "INTERCONSULTA"}:
            out = self._apply_cross_valoration_rule(
                out,
                current_sheet_name=current_sheet_name,
                id_col="IDENTIFICACION",
                fecha_col="FECHA",
                valor_col="VALOR",
            )

        return out

    def _build_out_cirugia(self, match_df: pd.DataFrame) -> pd.DataFrame:
        rel = self.df_rel_cirugia.copy()
        columns = [
            "FECHA", "NOMBRE", "IDENTIFICACION", "EPS", "CUPS", "PROCEDIMIENTO",
            "ESPECIALISTA", "EQUIPOS", "VALOR PROCEDIMIENTO", "VALOR EQUIPO",
            "VALOR TOTAL", "COLUMNA", "RELACION MEDICO", "PREAUTORIZACION",
            "VALOR CLINICA", "EQUIPO AUTORIZADO", "VALOR", "TOTAL", "USA_NUEVA_CONTRAOFERTA"
        ]
        if rel.empty:
            return pd.DataFrame(columns=columns)

        matched_rel = set(match_df["_rel_idx"].tolist()) if not match_df.empty else set()
        rel = rel.copy()
        rel["VALOR PROCEDIMIENTO"] = pd.to_numeric(rel.get("VALOR PROCEDIMIENTO REL", 0), errors="coerce").fillna(0)
        rel["VALOR EQUIPO"] = pd.to_numeric(rel.get("VALOR EQUIPO REL", 0), errors="coerce").fillna(0)
        rel["VALOR TOTAL"] = pd.to_numeric(rel.get("VALOR TOTAL REL", 0), errors="coerce").fillna(0)
        rel["VALOR CLINICA"] = rel.apply(lambda r: self._calc_valor_clinica_cirugia(r), axis=1)
        rel["EQUIPO AUTORIZADO"] = rel["EQUIPOS"].apply(self._resolve_equipo_autorizado)
        rel["VALOR"] = rel["EQUIPO AUTORIZADO"].apply(lambda x: self._equipo_autorizado_valor(x))
        rel["TOTAL"] = rel["VALOR CLINICA"] + rel["VALOR"]
        # =====================================
        # NUEVA REGLA COOSALUD
        # =====================================

        rel["USA_NUEVA_CONTRAOFERTA"] = rel.apply(
            lambda r: any(
                self._usa_nueva_contraoferta(
                    code,
                    r.get("EPS", "")
                )
                for code in self._split_codes(
                    r.get("CUPS", "")
                )
            ),
            axis=1
        )
        rel["PREAUTORIZACION"] = rel.index.map(lambda i: "PREAUTORIZACION" if i in matched_rel else "")

        self.cirugia_totals = {
            "VALOR PROCEDIMIENTO": float(rel["VALOR PROCEDIMIENTO"].sum()),
            "VALOR EQUIPO": float(rel["VALOR EQUIPO"].sum()),
            "VALOR TOTAL": float(rel["VALOR TOTAL"].sum()),
            "VALOR CLINICA": float(rel["VALOR CLINICA"].sum()),
            "VALOR": float(rel["VALOR"].sum()),
            "TOTAL": float(rel["TOTAL"].sum()),
        }

        return rel[[
            "FECHA_STR", "NOMBRE", "IDENTIFICACION", "EPS", "CUPS", "PROCEDIMIENTO",
            "ESPECIALISTA", "EQUIPOS", "VALOR PROCEDIMIENTO", "VALOR EQUIPO",
            "VALOR TOTAL", "COLUMNA", "RELACION MEDICO", "PREAUTORIZACION",
            "VALOR CLINICA", "EQUIPO AUTORIZADO", "VALOR", "TOTAL", "USA_NUEVA_CONTRAOFERTA"
        ]].rename(columns={"FECHA_STR": "FECHA"})

    def _calc_procedure_value(
        self,
        cups_value,
        eps=""
    )->float:

        codes=self._split_codes(
            cups_value
        )

        return float(
            sum(
                self._get_tarifa_procedimiento(
                    code,
                    eps
                )
                for code in codes
            )
        )

    def _resolve_equipo_autorizado(self, equipo_val) -> str:
        equipo = self._normalize_name(equipo_val)
        if self.EQUIPO_AUTORIZADO in equipo:
            return self.EQUIPO_AUTORIZADO
        return ""

    def _calc_valor_clinica_cirugia(self, row) -> float:

        codes = self._split_codes(
            row.get("CUPS", "")
        )

        fecha_norm = pd.to_datetime(
            row.get("FECHA"),
            errors="coerce"
        )

        fecha_norm = (
            fecha_norm.normalize()
            if not pd.isna(fecha_norm)
            else pd.NaT
        )

        documento = self._normalize_id(
            row.get("IDENTIFICACION")
        )

        if (
            not self.df_comprobante.empty
            and documento
            and not pd.isna(fecha_norm)
        ):

            comp = self.df_comprobante.copy()

            comp = comp[
                (
                    comp["DOCUMENTO"].astype(str)
                    == documento
                )
                &
                (
                    comp["_fecha_norm"]
                    == fecha_norm
                )
            ]

            if not comp.empty:

                total_vals = pd.to_numeric(
                    comp["VALOR TOTAL"],
                    errors="coerce"
                ).fillna(0)

                total_group = float(
                    total_vals.max()
                )

                if total_group > 0:
                    return total_group

                if codes:

                    comp_codes = comp[
                        comp["COD_PROCED"]
                        .astype(str)
                        .isin(codes)
                    ]

                    if not comp_codes.empty:

                        return float(
                            pd.to_numeric(
                                comp_codes["VALOR CLINICA"],
                                errors="coerce"
                            )
                            .fillna(0)
                            .sum()
                        )

        # ==========================================
        # NUEVA REGLA COOSALUD
        # ==========================================

        eps = row.get(
            "EPS",
            ""
        )

        return float(
            sum(
                self._get_tarifa_procedimiento(
                    code,
                    eps
                )
                for code in codes
            )
        )

    def _equipo_autorizado_valor(self, equipo_autorizado: str) -> float:
        return float(self.tarifario_equipo_map.get(
            equipo_autorizado,
            500000 if equipo_autorizado else 0
        ))

    def build_pendientes(self):
        self._log("Construyendo hoja PENDIENTES X FACT...")
        paid_valoration_keys = set(self._build_global_paid_valoration_map().keys())

        sections = []
        sections.extend(
            self._build_pending_section(
                self.df_rel_interconsulta,
                self.df_out_interconsulta,
                "INTERCONSULTAS",
                paid_valoration_keys=paid_valoration_keys,
            )
        )
        sections.extend(
            self._build_pending_section(
                self.df_rel_seguimiento,
                self.df_out_seguimiento,
                "SEGUIMIENTO",
                paid_valoration_keys=paid_valoration_keys,
            )
        )
        sections.extend(
            self._build_pending_section(
                self.df_rel_consulta,
                self.df_out_consulta,
                "CONSULTA EXTERNA",
                paid_valoration_keys=paid_valoration_keys,
            )
        )
        sections.extend(
            self._build_pending_section(
                self.df_rel_cirugia,
                self.df_out_cirugia,
                "CIRUGIA",
                paid_valoration_keys=set(),
            )
        )
        self.df_pendientes = pd.DataFrame(sections)

    def _build_pending_section(
        self,
        rel_df: pd.DataFrame,
        out_df: pd.DataFrame,
        titulo: str,
        paid_valoration_keys: set[tuple[str, pd.Timestamp]] | None = None,
    ) -> List[Dict[str, object]]:
        rows: List[Dict[str, object]] = []
        if rel_df is None or rel_df.empty:
            return rows

        if paid_valoration_keys is None:
            paid_valoration_keys = set()

        title = f"PENDIENTES X FACTURAR {titulo} UROLOGY {self._month_name()} {self.year}"
        rows.append({"TIPO": "TITLE", "A": title})
        rows.append({"TIPO": "BLANK"})

        if titulo == "CONSULTA EXTERNA":
            header = ["FECHA", "CEDULA", "NOMBRE", "ESPECIALISTA", "OBSERVACION"]
        elif titulo == "CIRUGIA":
            header = ["FECHA", "NOMBRE", "IDENTIFICACION", "EPS", "PROCEDIMIENTO", "ESPECIALISTA", "OBSERVACION"]
        else:
            header = ["FECHA", "NOMBRE", "IDENTIFICACION", "EPS", "ESPECIALISTA", "OBSERVACION"]

        rows.append({"TIPO": "HEADER", **{chr(65 + i): h for i, h in enumerate(header)}})

        matched_ids = set()
        if out_df is not None and not out_df.empty and "PREAUTORIZACION" in out_df.columns:
            matched_ids = set(
                out_df.loc[
                    out_df["PREAUTORIZACION"].astype(str).str.upper().eq("PREAUTORIZACION"),
                    "COLUMNA"
                ].astype(str).tolist()
            ) if "COLUMNA" in out_df.columns else set()

        for _, r in rel_df.iterrows():
            if r["COLUMNA"] in matched_ids:
                continue

            if titulo in {"INTERCONSULTAS", "SEGUIMIENTO"} and self._to_number(r.get("VALOR_RELACION", 0)) == 0:
                continue

            if r.get("NO_FACTURABLE", False):
                continue

            if titulo in {"INTERCONSULTAS", "SEGUIMIENTO", "CONSULTA EXTERNA"}:
                rel_key = (
                    self._normalize_id(r.get("IDENTIFICACION")),
                    pd.to_datetime(r.get("FECHA"), errors="coerce").normalize()
                    if pd.notna(pd.to_datetime(r.get("FECHA"), errors="coerce")) else pd.NaT
                )
                if rel_key[0] and pd.notna(rel_key[1]) and rel_key in paid_valoration_keys:
                    continue

            if titulo == "CONSULTA EXTERNA":
                rows.append({
                    "TIPO": "DATA",
                    "A": r["FECHA_STR"],
                    "B": r["IDENTIFICACION"],
                    "C": r["NOMBRE"],
                    "D": r["ESPECIALISTA"],
                    "E": "",
                    
                })
            elif titulo == "CIRUGIA":
                rows.append({
                    "TIPO": "DATA",
                    "A": r["FECHA_STR"],
                    "B": r["NOMBRE"],
                    "C": r["IDENTIFICACION"],
                    "D": r["EPS"],
                    "E": r["PROCEDIMIENTO"],
                    "F": r["ESPECIALISTA"],
                    "G": "",
                })
            else:
                rows.append({
                    "TIPO": "DATA",
                    "A": r["FECHA_STR"],
                    "B": r["NOMBRE"],
                    "C": r["IDENTIFICACION"],
                    "D": r["EPS"],
                    "E": r["ESPECIALISTA"],
                    "F": "",
                })

        rows.append({"TIPO": "BLANK"})
        rows.append({"TIPO": "BLANK"})
        return rows

    def build_observacion(self):
        self.df_observacion = pd.DataFrame()

    # =========================================================
    # EXPORT
    # =========================================================

    def export(self):
        self._log("Exportando archivo final Urology...")
        with pd.ExcelWriter(self.output_path, engine="openpyxl") as writer:
            self._prepare_output_df(self.df_anulados).to_excel(writer, sheet_name=self.SHEET_ANULADOS, index=False)
            self._prepare_output_df(self.df_duplicados).to_excel(writer, sheet_name=self.SHEET_DUPLICADOS, index=False)
            self._prepare_output_df(self.df_pre).to_excel(writer, sheet_name=self.SHEET_PRE_UROLOGY, index=False)
            self._prepare_output_df(self.df_comprobante).to_excel(writer, sheet_name=self.SHEET_COMPROBANTE, index=False)

            self._prepare_output_df(self.df_out_cirugia).to_excel(writer, sheet_name=self.SHEET_CIRUGIA, index=False)
            self._build_pre_export(self.df_pre_cirugia).to_excel(writer, sheet_name=self.SHEET_PRE_CIRUGIA, index=False)

            self._prepare_output_df(self.df_out_interconsulta).to_excel(writer, sheet_name=self.SHEET_INTERCONSULTA, index=False)
            self._build_pre_export(self.df_pre_inter).to_excel(writer, sheet_name=self.SHEET_PRE_INTER, index=False)

            self._prepare_output_df(self.df_out_seguimiento).to_excel(writer, sheet_name=self.SHEET_SEGUIMIENTO, index=False)
            self._build_pre_export(self.df_pre_seg).to_excel(writer, sheet_name=self.SHEET_PRE_SEG, index=False)

            self._prepare_output_df(self.df_out_consulta).to_excel(writer, sheet_name=self.SHEET_CONSULTA, index=False)
            self._build_pre_export(self.df_pre_cons).to_excel(writer, sheet_name=self.SHEET_PRE_CONS, index=False)

            self._write_pendientes_sheet(writer)
            self._prepare_output_df(self.df_total).to_excel(writer, sheet_name=self.SHEET_TOTAL, index=False, header=False)

            wb = writer.book
            for s in [
                self.SHEET_ANULADOS, self.SHEET_DUPLICADOS, self.SHEET_PRE_UROLOGY, self.SHEET_COMPROBANTE,
                self.SHEET_CIRUGIA, self.SHEET_PRE_CIRUGIA, self.SHEET_INTERCONSULTA, self.SHEET_PRE_INTER,
                self.SHEET_SEGUIMIENTO, self.SHEET_PRE_SEG, self.SHEET_CONSULTA, self.SHEET_PRE_CONS, self.SHEET_TOTAL
            ]:
                self._apply_standard_style(wb[s])

            self._append_cirugia_total_row(
    wb[self.SHEET_CIRUGIA]
)

# =====================================
# NUEVA REGLA COOSALUD
# Resaltar pacientes nueva contraoferta
# =====================================

            self._highlight_nueva_contraoferta(
                wb[self.SHEET_CIRUGIA]
            )

            self._apply_relation_summary(
                wb[self.SHEET_CIRUGIA],
                self.df_out_cirugia,
                summary_type="cirugia"
            )
            self._apply_relation_summary(wb[self.SHEET_INTERCONSULTA], self.df_out_interconsulta, summary_type="interconsulta")
            self._apply_relation_summary(wb[self.SHEET_SEGUIMIENTO], self.df_out_seguimiento, summary_type="seguimiento")
            self._apply_relation_summary(wb[self.SHEET_CONSULTA], self.df_out_consulta, summary_type="consulta")
            self._apply_total_style(wb[self.SHEET_TOTAL])
            self._apply_pendientes_style(wb[self.SHEET_PENDIENTES])

    def _prepare_output_df(self, df: Optional[pd.DataFrame]) -> pd.DataFrame:
        if df is None or df.empty:
            return pd.DataFrame()
        cols = [c for c in df.columns if not str(c).startswith("_")]
        return df[cols].copy()

    def _build_pre_export(
            self,
            df: pd.DataFrame
    ) -> pd.DataFrame:

        if df is None or df.empty:
            return pd.DataFrame()

        df = df.copy()

        # ==================================================
        # ELIMINAR COLUMNAS TECNICAS / BASURA
        # ==================================================

        drop_exact = {
            "NOMBRE",
            "EPS",
            "ESPECIALISTA",
            "VALOR_RELACION",
            "TIPO",
            "CODIGO_REL",
            "PROCEDIMIENTO_REL",
        }

        drop_cols = [
            c for c in df.columns
            if (
                c.endswith("_base")
                or c.endswith("_rel")
                or c.startswith("_")
                or c in drop_exact
            )
        ]

        df = df.drop(
            columns=[
                c for c in drop_cols
                if c in df.columns
            ],
            errors="ignore"
        )

        # ==================================================
        # REORDENAR COLUMNAS
        # ==================================================

        ordered = list(df.columns)

        # quitar auxiliares temporalmente
        for col in [
            "COLUMNA",
            "PREAUTORIZACION",
            "RELACION MEDICO"
        ]:

            if col in ordered:
                ordered.remove(col)

        # insertar despues de SALDO
        saldo_col = None

        if "SALDO" in ordered:
            saldo_col = "SALDO"

        elif "VLR. A AUTORIZAR" in ordered:
            saldo_col = "VLR. A AUTORIZAR"

        if saldo_col:

            saldo_idx = ordered.index(
                saldo_col
            ) + 1

            ordered = (
                ordered[:saldo_idx]
                + [
                    "COLUMNA",
                    "PREAUTORIZACION",
                    "RELACION MEDICO"
                ]
                + ordered[saldo_idx:]
            )

        df = df[
            [
                c for c in ordered
                if c in df.columns
            ]
        ]

        return df

    def _write_pendientes_sheet(self, writer):
        self.df_pendientes.to_excel(writer, sheet_name=self.SHEET_PENDIENTES, index=False, header=False)
        ws = writer.book[self.SHEET_PENDIENTES]
        ws.column_dimensions["A"].hidden = True

    def _apply_standard_style(self, ws):
        header_fill = PatternFill("solid", fgColor="D9EAF7")
        thin = Side(style="thin", color="B7C9D6")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        for cell in ws[1]:
            cell.font = Font(bold=True)
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border
        for row in ws.iter_rows():
            for cell in row:
                cell.border = border
                if cell.row > 1:
                    cell.alignment = Alignment(vertical="center", wrap_text=True)
        self._auto_width(ws)
        ws.freeze_panes = "A2"

    def _append_cirugia_total_row(self, ws):
        if self.df_out_cirugia is None or self.df_out_cirugia.empty:
            return
        r = ws.max_row + 1
        ws.cell(r, 1, "TOTAL")
        ws.cell(r, 9, self.cirugia_totals.get("VALOR PROCEDIMIENTO", 0))
        ws.cell(r, 10, self.cirugia_totals.get("VALOR EQUIPO", 0))
        ws.cell(r, 11, self.cirugia_totals.get("VALOR TOTAL", 0))
        ws.cell(r, 15, self.cirugia_totals.get("VALOR CLINICA", 0))
        ws.cell(r, 17, self.cirugia_totals.get("VALOR", 0))
        ws.cell(r, 18, self.cirugia_totals.get("TOTAL", 0))

        yellow = PatternFill("solid", fgColor="FFF2CC")
        red_font = Font(color="FF0000", bold=True)
        thin = Side(style="thin", color="000000")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        for c in [1, 9, 10, 11, 15, 17, 18]:
            ws.cell(r, c).fill = yellow
            ws.cell(r, c).font = red_font
            ws.cell(r, c).border = border
            ws.cell(r, c).alignment = Alignment(horizontal="center", vertical="center")
            
    def _highlight_nueva_contraoferta(self, ws):

        if self.df_out_cirugia is None or self.df_out_cirugia.empty:
            return

        amarillo = PatternFill(
            "solid",
            fgColor="FFFF00"
        )

        headers = {
            ws.cell(1, c).value: c
            for c in range(
                1,
                ws.max_column + 1
            )
        }

        flag_col = headers.get(
            "USA_NUEVA_CONTRAOFERTA"
        )

        if not flag_col:
            return

        for fila in range(
            2,
            ws.max_row + 1
        ):

            usa = ws.cell(
                fila,
                flag_col
            ).value

            if usa is True:

                for col in range(
                    1,
                    flag_col
                ):

                    ws.cell(
                        fila,
                        col
                    ).fill = amarillo


        # ocultar columna auxiliar
        letra_col = get_column_letter(
            flag_col
        )

        ws.column_dimensions[
            letra_col
        ].hidden = True        

    def _apply_relation_summary(self, ws, df: pd.DataFrame, summary_type: str):
        start_row = max(ws.max_row + 3, 5)
        yellow = PatternFill("solid", fgColor="FFF2CC")
        red_font = Font(color="FF0000", bold=True)
        bold = Font(bold=True)
        thin = Side(style="thin", color="000000")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        total_rel = len(df) if df is not None else 0
        pre_count = 0
        no_cobradas = 0
        no_fact = 0

        if df is not None and not df.empty and "PREAUTORIZACION" in df.columns:
            df_work = df.copy()
            df_work["_valor_num"] = pd.to_numeric(df_work.get("VALOR", 0), errors="coerce").fillna(0)

            if "OBSERVACION" not in df_work.columns:
                df_work["OBSERVACION"] = ""

            no_fact_cross = df_work["OBSERVACION"].astype(str).str.contains(
                "NO FACTURABLE-MISMA FECHA",
                case=False,
                na=False
            )

            no_fact_preauth = df_work["PREAUTORIZACION"].astype(str).str.upper().eq("NO FACTURABLE")
            no_fact = int((no_fact_cross | no_fact_preauth).sum())

            if summary_type in {"interconsulta", "seguimiento"}:
                no_cobradas = int(
                    ((df_work["_valor_num"] == 0) & ~no_fact_cross & ~no_fact_preauth).sum()
                )
                pre_count = int(
                    (
                        df_work["PREAUTORIZACION"].astype(str).str.upper().eq("PREAUTORIZACION")
                        & (df_work["_valor_num"] > 0)
                    ).sum()
                )
            elif summary_type == "consulta":
                pre_count = int(
                    df_work["PREAUTORIZACION"].astype(str).str.upper().eq("PREAUTORIZACION").sum()
                )
            else:
                pre_count = int(
                    df_work["PREAUTORIZACION"].astype(str).str.upper().eq("PREAUTORIZACION").sum()
                )

        pendientes = total_rel - pre_count - no_cobradas - no_fact
        diff = total_rel - (pre_count + no_cobradas + no_fact + pendientes)

        labels = [("RELACION MEDICO", total_rel)]

        if summary_type in {"interconsulta", "seguimiento"}:
            labels.append(("NO COBRADAS", no_cobradas))
            labels.append(("NO FACTURABLE", no_fact))
            labels.append(("PREAUTORIZACION", pre_count))
        elif summary_type == "consulta":
            labels.append(("NO FACTURABLE", no_fact))
            labels.append(("PREAUTORIZACION", pre_count))
        else:
            labels.append(("PREAUTORIZACION", pre_count))

        labels.append(("PENDIENTES X FACT", pendientes))
        labels.append(("DIF", diff))

        col_label = 2 if summary_type == "consulta" else (6 if summary_type == "cirugia" else 3)
        col_value = col_label + 2

        for idx, (label, value) in enumerate(labels):
            r = start_row + idx
            ws.cell(r, col_label, label)
            ws.cell(r, col_value, value)
            for c in range(col_label, col_value + 1):
                ws.cell(r, c).border = border
                ws.cell(r, c).fill = yellow
                ws.cell(r, c).font = red_font if label == "DIF" else bold

        self._auto_width(ws)

    def _apply_total_style(self, ws):
        yellow = PatternFill("solid", fgColor="FFF2CC")
        blue = PatternFill("solid", fgColor="D9EAF7")
        bold = Font(bold=True)
        thin = Side(style="thin", color="000000")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        for r in range(1, ws.max_row + 1):
            for c in range(1, ws.max_column + 1):
                cell = ws.cell(r, c)
                if cell.value not in (None, ""):
                    cell.border = border
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                    if r in {1, 6, 12} or str(cell.value).upper() == "TOTAL":
                        cell.fill = yellow if str(cell.value).upper() == "TOTAL" else blue
                        cell.font = bold
        self._auto_width(ws)

    def _apply_pendientes_style(self, ws):
        yellow_fill = PatternFill("solid", fgColor="FFFF00")
        header_fill = PatternFill("solid", fgColor="D9EAF7")
        red_font = Font(color="FF0000", bold=True)
        bold_font = Font(bold=True)
        thin = Side(style="thin", color="000000")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        max_row = ws.max_row
        max_col = 9

        ws.column_dimensions["A"].hidden = True

        r = 1
        while r <= max_row:
            marker = self._safe_str(ws.cell(r, 1).value).upper()

            if marker == "TITLE":
                try:
                    ws.unmerge_cells(f"B{r}:I{r}")
                except Exception:
                    pass
                ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=9)

                title_cell = ws.cell(r, 2)
                title_cell.fill = yellow_fill
                title_cell.font = red_font
                title_cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                title_cell.border = border

                for c in range(2, 10):
                    cell = ws.cell(r, c)
                    cell.fill = yellow_fill
                    cell.font = red_font
                    cell.border = border
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

                ws.row_dimensions[r].height = 24

            elif marker == "HEADER":
                c = 2
                while c <= max_col and self._safe_str(ws.cell(r, c).value) != "":
                    cell = ws.cell(r, c)
                    cell.fill = header_fill
                    cell.font = bold_font
                    cell.border = border
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                    c += 1

            elif marker == "DATA":
                c = 2
                while c <= max_col:
                    cell = ws.cell(r, c)
                    if self._safe_str(cell.value) != "" or c <= 8:
                        cell.border = border
                        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                    c += 1

            r += 1

        ws.column_dimensions["B"].width = 14
        ws.column_dimensions["C"].width = 24
        ws.column_dimensions["D"].width = 28
        ws.column_dimensions["E"].width = 36
        ws.column_dimensions["F"].width = 22
        ws.column_dimensions["G"].width = 16
        ws.column_dimensions["H"].width = 18
        ws.column_dimensions["I"].width = 18

        ws.freeze_panes = "B1"

    def _auto_width(self, ws):
        for col_cells in ws.columns:
            max_length = 0
            col_letter = get_column_letter(col_cells[0].column)
            if ws.column_dimensions[col_letter].hidden:
                continue
            for cell in col_cells:
                val = "" if cell.value is None else str(cell.value)
                max_length = max(max_length, min(len(val), 50))
            ws.column_dimensions[col_letter].width = max(12, min(max_length + 2, 45))

    def _build_total_sheet(self) -> pd.DataFrame:
        urology_cir = pd.to_numeric(
            self.df_out_cirugia.get("VALOR PROCEDIMIENTO", pd.Series(dtype=float)),
            errors="coerce"
        ).fillna(0).sum()
        urology_equ = pd.to_numeric(
            self.df_out_cirugia.get("VALOR EQUIPO", pd.Series(dtype=float)),
            errors="coerce"
        ).fillna(0).sum()
        urology_int = pd.to_numeric(
            self.df_out_interconsulta.get(
                "VALOR",
                pd.Series(dtype=float)
            ),
            errors="coerce"
        ).fillna(0).sum()
        urology_seg = pd.to_numeric(
            self.df_out_seguimiento.get(
                "VALOR",
                pd.Series(dtype=float)
            ),
            errors="coerce"
        ).fillna(0).sum()
        urology_cons = pd.to_numeric(
            self.df_out_consulta.get(
                "VALOR",
                pd.Series(dtype=float)
            ),
            errors="coerce"
        ).fillna(0).sum()

        clinica_cir = pd.to_numeric(
            self.df_out_cirugia.get("VALOR CLINICA", pd.Series(dtype=float)),
            errors="coerce"
        ).fillna(0).sum()
        clinica_equ = pd.to_numeric(
            self.df_out_cirugia.get("VALOR", pd.Series(dtype=float)),
            errors="coerce"
        ).fillna(0).sum()
        clinica_int = urology_int
        clinica_seg = urology_seg
        clinica_cons = urology_cons

        total_rows = [
            ["UROLOGY S.A.S", "", "", "", "", "", "CLINICA", ""],
            ["CIRUGIA", urology_cir, "", "", "", "", "CIRUGIA", clinica_cir],
            ["EQUIPOS", urology_equ, "", "", "", "", "EQUIPOS", clinica_equ],
            ["INTERCONSULTAS", urology_int, "", "", "", "", "INTERCONSULTAS", clinica_int],
            ["SEGUIMIENTO", urology_seg, "", "", "", "", "SEGUIMIENTO", clinica_seg],
            ["CONSULTA EXTERNA", urology_cons, "", "", "", "", "CONSULTA EXTERNA", clinica_cons],
            ["TOTAL", urology_cir + urology_equ + urology_int + urology_seg + urology_cons, "", "", "", "", "TOTAL",
             clinica_cir + clinica_equ + clinica_int + clinica_seg + clinica_cons],
        ]
        return pd.DataFrame(total_rows)

    # =========================================================
    # HELPERS
    # =========================================================

    def _normalize_name(self, value) -> str:
        txt = self._safe_str(value).upper().replace("\n", " ").replace("\t", " ")
        txt = re.sub(r"\s+", " ", txt)
        return txt.strip()

    def _normalize_invoice(self, value) -> str:
        txt = self._safe_str(value)
        if txt.endswith(".0"):
            txt = txt[:-2]
        return txt.strip()

    def _normalize_id(self, value) -> str:
        txt = self._safe_str(value).strip()
        if txt.endswith(".0"):
            txt = txt[:-2]
        return re.sub(r"\D", "", txt)

    def _normalize_code(self, value) -> str:
        txt = self._safe_str(value)
        txt = txt.replace(".0", "")
        found = re.findall(r"\d+", txt)
        return found[0] if found else ""

    def _split_codes(self, value) -> List[str]:
        txt = self._safe_str(value).replace(".0", "")
        return re.findall(r"\d{4,}", txt)
    
    def _get_tarifa_procedimiento(
        self,
        code: str,
        eps: str = ""
    ) -> float:

        code = self._normalize_code(code)

        eps_norm = self._normalize_name(eps)

        # ==========================================
        # NUEVA REGLA COOSALUD
        # ==========================================

        es_coosalud = (
            "COOSALUD" in eps_norm
        )

        if es_coosalud:

            valor = self.tarifario_coosalud_map.get(
                code
            )

            if valor and valor > 0:
                return valor

        # fallback automático
        return self.tarifario_proc_map.get(
            code,
            0
        )
        
    def _usa_nueva_contraoferta(
        self,
        code:str,
        eps:str=""
    )->bool:

        code=self._normalize_code(code)

        eps_norm=self._normalize_name(eps)

        es_coosalud=(
            "COOSALUD" in eps_norm
        )

        if not es_coosalud:
            return False

        return (
            code in self.tarifario_coosalud_map
        )    

    def _to_number(self, value) -> float:
        if value is None:
            return 0.0
        if isinstance(value, (int, float)):
            return float(value)
        txt = str(value).strip().replace("$", "").replace(",", "")
        txt = txt.replace("%", "")
        try:
            return float(txt)
        except Exception:
            return 0.0

    def _round_half_up(self, value) -> float:
        return float(Decimal(str(value)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))

    def _month_name(self) -> str:
        names = {
            1: "ENERO", 2: "FEBRERO", 3: "MARZO", 4: "ABRIL", 5: "MAYO", 6: "JUNIO",
            7: "JULIO", 8: "AGOSTO", 9: "SEPTIEMBRE", 10: "OCTUBRE", 11: "NOVIEMBRE", 12: "DICIEMBRE",
        }
        return names.get(self.month or datetime.now().month, "MES")