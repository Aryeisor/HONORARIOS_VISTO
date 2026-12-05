import re
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from honorarios_app.specialties.base_vistos import BaseVistos


class PediatriaVistos(BaseVistos):
    """
    Automatización de honorarios para Cirugía Pediátrica.

    Entradas obligatorias en el workbook consolidado:
    - sheet0 / sheet(0) / sheet(2)
    - CIRUGIA PEDIATRICA
    - HOSVIREPORT
    - CIRUGIA (o ENE26 como alias)
    - CONSULTA
    - INTERCONSULTA (o INTERCONS como alias)

    Reglas incluidas:
    - Limpieza base: sin nombre, anulados, duplicados.
    - Cruce PRE por cirugía, consulta e interconsulta.
    - Parseo de relaciones médicas con fechas DD/MM/YYYY a partir del día del mes.
    - Forward-fill controlado en cirugía y consultas por bloque.
    - Control postoperatorio: consulta/interconsulta dentro de 15 días desde cirugía previa no se liquida.
    - Prepagadas: valor fijo 76755.
    - Multiprocedimiento: 100% si es único; para múltiples usa HOSVIREPORT como apoyo y regla por vía como respaldo.
    """

    SHEET_TARIFARIO = "CIRUGIA PEDIATRICA"
    SHEET_HOSVI = "HOSVIREPORT"

    OUT_SHEET2 = "sheet(2)"
    OUT_DUPLICADOS = "DUPLICADOS"
    OUT_ANULADOS = "ANULADOS"
    OUT_PRE_PROC = "PRE PROCEDIMIENTOS"
    OUT_PROC = "PROCEDIMIENTOS"
    OUT_COMPROBANTE = "COMPROBANTE"
    OUT_PRE_CONS = "PRE CONSULTAS"
    OUT_CONS = "CONSULTA"
    OUT_PRE_INTER = "PRE INTERCONSULTAS"
    OUT_INTER = "INTERCONSULTAS"
    OUT_PEND = "PENDIENTES X FACT"
    OUT_OBS = "OBSERVACION"
    OUT_TOTAL = "TOTAL"

    PROC_PRIMERA = "890238"
    PROC_CONTROL = "890338"
    PROC_INTERCONS = "890438"
    NOMBRE_TARIFAS = "Pediatría"
    POSTOP_DIAS = 15

    PROCEDURE_VIA_PATTERNS = [
        ("LAPAROSCOPICA", ["LAPAROSCOP", "POR LAPAROSCOPIA"]),
        ("TORACOSCOPICA", ["TORACOSCOP"]),
        ("ENDOSCOPICA", ["ENDOSCOP"]),
        ("ABIERTA", ["VIA ABIERTA", "VÍA ABIERTA", "ABIERTA", "ABIERTO"]),
        ("PERCUTANEA", ["PERCUTAN", "PERCUTÁN"]),
        ("CUTANEA", ["CUTANEA", "CUTÁNEA", "TRANSCUTAN"]),
    ]

    def __init__(self, input_path, output_path, progress_cb=None):
        super().__init__(input_path, output_path, progress_cb)

        self.sheet_main_name: Optional[str] = None
        self.sheet_tarifario_name: Optional[str] = None
        self.sheet_hosvi_name: Optional[str] = None
        self.sheet_rel_cirugia_name: Optional[str] = None
        self.sheet_rel_consulta_name: Optional[str] = None
        self.sheet_rel_inter_name: Optional[str] = None

        self.month: Optional[int] = None
        self.year: Optional[int] = None

        self.wb = None
        self.colmap_main: Dict[str, str] = {}

        self.df_tarifario = pd.DataFrame()
        self.df_hosvi = pd.DataFrame()

        self.df_rel_cirugia = pd.DataFrame()
        self.df_rel_consulta = pd.DataFrame()
        self.df_rel_inter = pd.DataFrame()

        self.df_comprobante = pd.DataFrame()
        self.df_pre_proc = pd.DataFrame()
        self.df_pre_cons = pd.DataFrame()
        self.df_pre_inter = pd.DataFrame()

        self.df_out_proc = pd.DataFrame()
        self.df_out_cons = pd.DataFrame()
        self.df_out_inter = pd.DataFrame()

        self.df_total = pd.DataFrame()
        self.df_auditoria_match = pd.DataFrame()

        self.tarifario_map: Dict[str, Dict[str, object]] = {}
        self.tarifario_hoja: Dict[str, Dict[str, object]] = {}  # lo que trae el Excel (respaldo)
        self.hosvi_percent_map: Dict[Tuple[str, pd.Timestamp, str], float] = {}
        self.hosvi_group_map: Dict[Tuple[str, pd.Timestamp], List[float]] = {}

    # =========================================================
    # FLUJO
    # =========================================================

    def process(self):
        self._log("Iniciando procesamiento Pediatría...")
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
        self._log("Proceso Pediatría finalizado correctamente.")

    # =========================================================
    # CARGA
    # =========================================================

    def load_data(self):
        self._log("Cargando archivo Excel de Pediatría...")
        xls = pd.ExcelFile(self.input_path)
        sheet_names = xls.sheet_names
        upper_map = {self._safe_str(s).upper(): s for s in sheet_names}

        for name in ["SHEET0", "SHEET(0)", "SHEET(2)"]:
            if name in upper_map:
                self.sheet_main_name = upper_map[name]
                break

        self.sheet_tarifario_name = upper_map.get(self.SHEET_TARIFARIO.upper())
        self.sheet_hosvi_name = upper_map.get(self.SHEET_HOSVI.upper())

        self.sheet_rel_cirugia_name = None

        # 1) prioridad: hoja exacta CIRUGIA
        if "CIRUGIA" in upper_map:
            self.sheet_rel_cirugia_name = upper_map["CIRUGIA"]

        # 2) fallback: alias mensual tipo ENE26, FEB26, etc.
        if not self.sheet_rel_cirugia_name:
            period_pattern = re.compile(r"^(ENE|FEB|MAR|ABR|MAY|JUN|JUL|AGO|SEP|OCT|NOV|DIC)\d{0,2}$")
            for key, original_name in upper_map.items():
                if period_pattern.match(key.strip()):
                    self.sheet_rel_cirugia_name = original_name
                    break

        self.sheet_rel_consulta_name = upper_map.get("CONSULTA")
        self.sheet_rel_inter_name = upper_map.get("INTERCONSULTA") or upper_map.get("INTERCONS")

        missing = []
        if not self.sheet_main_name:
            missing.append("sheet0")
        if not self.sheet_rel_cirugia_name:
            missing.append("CIRUGIA")
        if not self.sheet_rel_consulta_name:
            missing.append("CONSULTA")
        if not self.sheet_rel_inter_name:
            missing.append("INTERCONSULTA")
        if missing:
            raise ValueError("Faltan hojas obligatorias para Pediatría: " + ", ".join(missing))

        raw_main = pd.read_excel(self.input_path, sheet_name=self.sheet_main_name, header=None)
        header_idx = self._find_main_header_row(raw_main)
        self.df_main = pd.read_excel(self.input_path, sheet_name=self.sheet_main_name, header=header_idx)
        self.df_main.columns = [self._clean_col_name(c) for c in self.df_main.columns]
        self.df_main = self.df_main.dropna(how="all").reset_index(drop=True)
        self.df_main["_source_row_id"] = range(len(self.df_main))
        self.colmap_main = self._resolve_main_columns(self.df_main.columns.tolist())

        if self.sheet_tarifario_name:
            self.df_tarifario = pd.read_excel(self.input_path, sheet_name=self.sheet_tarifario_name, header=None)
            self.tarifario_hoja = self._leer_tarifario_hoja()

        if self.sheet_hosvi_name:
            self.df_hosvi = pd.read_excel(self.input_path, sheet_name=self.sheet_hosvi_name, header=None)
            self._parse_hosvi()
        else:
            self.df_hosvi = pd.DataFrame()

        self.wb = load_workbook(self.input_path, data_only=True)
        self._infer_period(sheet_names)
        self._configure_output_sheet_names()
        self._cargar_tarifario()

    def _find_main_header_row(self, raw: pd.DataFrame) -> int:
        for idx in range(min(40, len(raw))):
            txt = " | ".join(self._clean_col_name(v).upper() for v in raw.iloc[idx].tolist())
            if "IDENTIFICACION PACIENTE" in txt and "NOMBRE PACIENTE" in txt and "CODIGO PROCEDIMIENTO" in txt:
                return idx
        return 0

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
            "estado": ["ESTADO"],
            "tip_id": ["TIP.ID. PACIENTE"],
            "movimiento": ["NO. MOVIMIENTO"],
        }
        resolved: Dict[str, str] = {}
        for key, alias_list in aliases.items():
            col = self._find_matching_column(columns, alias_list)
            if not col and key in {"factura", "identificacion", "nombre", "codigo_procedimiento", "procedimiento", "fecha_servicio", "saldo"}:
                raise ValueError(f"No se encontró la columna requerida '{key}' en la hoja principal.")
            resolved[key] = col
        return resolved

    def _leer_tarifario_hoja(self, ocurrencias: Optional[dict] = None) -> Dict[str, Dict[str, object]]:
        """Lee el tarifario de la hoja del Excel (ya no es obligatoria: sirve de respaldo).

        Si se pasa "ocurrencias", se anota en ella cada fila con valor ({("NORMAL", código): [filas]})
        para avisar de los códigos repetidos; no cambia lo que devuelve (gana la última fila).
        """
        header_idx = None
        for i in range(min(15, len(self.df_tarifario))):
            row_txt = " | ".join(self._safe_str(v).upper() for v in self.df_tarifario.iloc[i].tolist())
            if "CUPS" in row_txt and "DESCRIPCION" in row_txt:
                header_idx = i
                break
        if header_idx is None:
            raise ValueError("No se pudo identificar el encabezado del tarifario de Pediatría.")

        mapa: Dict[str, Dict[str, object]] = {}
        raw = self.df_tarifario.iloc[header_idx + 1 :].copy().reset_index(drop=True)
        for _, row in raw.iterrows():
            code = self._normalize_code(row.iloc[1] if len(row) > 1 else None)
            desc = self._normalize_name(row.iloc[2] if len(row) > 2 else None)
            valor = self._to_number(row.iloc[4] if len(row) > 4 else None)
            if not code or not desc or valor <= 0:
                continue
            mapa[code] = {"descripcion": desc, "valor": valor}
            if ocurrencias is not None:
                ocurrencias.setdefault(("NORMAL", code), []).append({"nombre": desc, "valor": valor})
        return mapa

    def _cargar_tarifario(self):
        """Arma el tarifario de la ejecución desde la base de tarifas."""
        for code, dato in self._tarifario_desde_base(
            self.tarifario_hoja, nombre_hoja=self.SHEET_TARIFARIO
        ).items():
            self.tarifario_map[code] = {
                "codigo": code,
                "descripcion": dato["descripcion"],
                "valor": dato["valor"],
                "via": self._infer_via(dato["descripcion"]),
            }

    def leer_tarifario_excel(self, repetidos: Optional[list] = None) -> List[Dict[str, object]]:
        """Filas de tarifa de la hoja del Excel de entrada, listas para importar a la base.

        Si se pasa una lista en "repetidos", se le agregan los códigos repetidos con valores distintos.
        """
        from honorarios_app.core.tarifas import repetidos_con_valores_distintos

        self.df_tarifario = pd.read_excel(self.input_path, sheet_name=self.SHEET_TARIFARIO, header=None)
        ocurrencias: Optional[dict] = {} if repetidos is not None else None
        mapa = self._leer_tarifario_hoja(ocurrencias=ocurrencias)
        if repetidos is not None:
            repetidos.extend(repetidos_con_valores_distintos(ocurrencias))
        return [{"codigo": c, "nombre": d["descripcion"], "valor": d["valor"]} for c, d in mapa.items()]

    def _parse_hosvi(self):
        raw = self.df_hosvi.copy()
        header = raw.iloc[0].tolist()
        raw = raw.iloc[1:].reset_index(drop=True)
        raw.columns = [self._clean_col_name(c) for c in header]
        raw = raw.dropna(how="all").reset_index(drop=True)
        if raw.empty:
            self.df_hosvi = raw
            return

        col_doc = self._find_matching_column(raw.columns.tolist(), ["DOCUMENTO"])
        col_proc = self._find_matching_column(raw.columns.tolist(), ["COD_PROCED", "COD_PROCEDIMIENTO"])
        col_fecha = self._find_matching_column(raw.columns.tolist(), ["FECHA_PROCED", "FECHA PROCED"])
        col_pct = self._find_matching_column(raw.columns.tolist(), ["%_FACTURADO", "% FACTURADO"])

        if not all([col_doc, col_proc, col_fecha, col_pct]):
            self.df_hosvi = raw
            return

        raw["_DOC"] = raw[col_doc].apply(self._match_id)
        raw["_PROC"] = raw[col_proc].apply(self._normalize_code)
        raw["_FECHA"] = pd.to_datetime(raw[col_fecha], errors="coerce").dt.normalize()
        raw["_PCT"] = pd.to_numeric(raw[col_pct], errors="coerce")
        raw = raw.dropna(subset=["_FECHA"]).reset_index(drop=True)
        self.df_hosvi = raw

        for _, r in raw.iterrows():
            key = (r["_DOC"], r["_FECHA"], r["_PROC"])
            if pd.notna(r["_PCT"]):
                self.hosvi_percent_map[key] = float(r["_PCT"])

        grp = raw.groupby(["_DOC", "_FECHA"], dropna=False)
        for (doc, fecha), g in grp:
            pcts = [float(x) for x in pd.to_numeric(g["_PCT"], errors="coerce").dropna().tolist()]
            self.hosvi_group_map[(doc, fecha)] = pcts

    def _infer_period(self, sheet_names: List[str]):
        joined = " ".join(self._safe_str(x).upper() for x in sheet_names + [self.input_path])
        month_map = {
            "ENERO": 1, "ENE": 1,
            "FEBRERO": 2, "FEB": 2,
            "MARZO": 3, "MAR": 3,
            "ABRIL": 4, "ABR": 4,
            "MAYO": 5, "MAY": 5,
            "JUNIO": 6, "JUN": 6,
            "JULIO": 7, "JUL": 7,
            "AGOSTO": 8, "AGO": 8,
            "SEPTIEMBRE": 9, "SETIEMBRE": 9, "SEP": 9,
            "OCTUBRE": 10, "OCT": 10,
            "NOVIEMBRE": 11, "NOV": 11,
            "DICIEMBRE": 12, "DIC": 12,
        }
        self.month = next((v for k, v in month_map.items() if re.search(rf"\b{k}\b", joined)), None)
        year_match = re.search(r"20\d{2}", joined)
        self.year = int(year_match.group()) if year_match else datetime.now().year

        if not self.month:
            fecha_col = self.colmap_main.get("fecha_servicio")
            fechas = pd.to_datetime(self.df_main[fecha_col], errors="coerce").dropna() if fecha_col else pd.Series(dtype="datetime64[ns]")
            if not fechas.empty:
                self.month = int(fechas.min().month)
                self.year = int(fechas.min().year)
            else:
                self.month = datetime.now().month

    def _configure_output_sheet_names(self):
        month_abbr = {
            1: "ENE", 2: "FEB", 3: "MAR", 4: "ABR", 5: "MAY", 6: "JUN",
            7: "JUL", 8: "AGO", 9: "SEP", 10: "OCT", 11: "NOV", 12: "DIC",
        }
        abbr = month_abbr.get(int(self.month or datetime.now().month), datetime.now().strftime("%b").upper()[:3])
        yy = str(int(self.year or datetime.now().year))[-2:]
        period_label = f"{abbr}{yy}"

        self.OUT_PRE_PROC = f"PRE PROCEDIMIENTOS {period_label}"
        self.OUT_PROC = f"PROCEDIMIENTOS {period_label}"
        self.OUT_PRE_CONS = f"PRE CONSULTAS {period_label}"
        self.OUT_CONS = f"CONSULTA {period_label}"
        self.OUT_PRE_INTER = f"PRE INTERCONSULTAS {period_label}"
        self.OUT_INTER = f"INTERCONSULTAS {period_label}"

    # =========================================================
    # LIMPIEZA BASE
    # =========================================================

    def process_anulados(self):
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
        tmp["_KEY"] = (
            tmp[fac].apply(self._normalize_invoice)
            + "|" + tmp[doc].apply(self._match_id)
            + "|" + tmp[proc].apply(self._normalize_code)
            + "|" + pd.to_datetime(tmp[fecha], errors="coerce").dt.strftime("%Y-%m-%d").fillna("")
        )
        tmp["_SALDO"] = pd.to_numeric(tmp[saldo], errors="coerce").fillna(0)
        grp = tmp.groupby("_KEY")["_SALDO"].agg(total="sum", min_val="min", max_val="max", count="count")
        anul_keys = grp[(grp["count"] >= 2) & (grp["total"].round(2) == 0) & (grp["min_val"] < 0) & (grp["max_val"] > 0)].index
        self.df_anulados = tmp[tmp["_KEY"].isin(anul_keys)].copy()
        self.df_anulados.drop(columns=["_KEY", "_SALDO"], inplace=True, errors="ignore")

    def process_duplicados(self):
        base = self._get_working_base_excluding([self.df_sin_nombre, self.df_anulados]).copy()
        if base.empty:
            self.df_duplicados = pd.DataFrame(columns=self.df_main.columns)
            return

        fac = self.colmap_main["factura"]
        doc = self.colmap_main["identificacion"]
        proc = self.colmap_main["codigo_procedimiento"]
        fecha = self.colmap_main["fecha_servicio"]
        saldo = self.colmap_main["saldo"]

        consult_codes = {self.PROC_PRIMERA, self.PROC_CONTROL, self.PROC_INTERCONS}
        tmp = base.copy()
        tmp["_FAC"] = tmp[fac].apply(self._normalize_invoice)
        tmp["_DOC"] = tmp[doc].apply(self._match_id)
        tmp["_PROC"] = tmp[proc].apply(self._normalize_code)
        tmp["_FECHA"] = pd.to_datetime(tmp[fecha], errors="coerce").dt.normalize()
        tmp["_VALOR"] = pd.to_numeric(tmp[saldo], errors="coerce").fillna(0)
        tmp = tmp[tmp["_PROC"].isin(consult_codes)].copy()

        if tmp.empty:
            self.df_duplicados = pd.DataFrame(columns=base.columns)
            return

        exact_keep = tmp.sort_values(["_FAC", "_DOC", "_PROC", "_FECHA", "_VALOR"]).drop_duplicates(["_FAC", "_DOC", "_PROC", "_FECHA"], keep="first")
        dup_exact_ids = set(tmp.index) - set(exact_keep.index)

        day_candidates = exact_keep[exact_keep["_PROC"].isin(consult_codes)].copy()
        day_sorted = day_candidates.sort_values(["_DOC", "_FECHA", "_VALOR"]) 
        keep_day_idx = day_sorted.groupby(["_DOC", "_FECHA"], dropna=False).head(1).index
        dup_day_ids = set(day_sorted.index) - set(keep_day_idx)

        dup_ids = sorted(dup_exact_ids.union(dup_day_ids))
        self.df_duplicados = tmp.loc[dup_ids].copy() if dup_ids else pd.DataFrame(columns=tmp.columns)
        self.df_duplicados.drop(columns=["_FAC", "_DOC", "_PROC", "_FECHA", "_VALOR"], inplace=True, errors="ignore")

    def build_sheet2(self):
        self.df_sheet2 = self._get_working_base_excluding([self.df_sin_nombre, self.df_anulados, self.df_duplicados]).copy()

    # =========================================================
    # RELACIONES MÉDICO
    # =========================================================

    def parse_relacion_medico(self):
        self._log("Parseando hojas del médico...")
        self.df_rel_cirugia = self._parse_rel_cirugia()
        self.df_rel_consulta = self._parse_rel_consulta()
        self.df_rel_inter = self._parse_rel_interconsulta()
        self.df_comprobante = pd.DataFrame()

    def _parse_rel_cirugia(self) -> pd.DataFrame:
        raw = pd.read_excel(self.input_path, sheet_name=self.sheet_rel_cirugia_name, header=None)
        header_idx = self._find_header_idx(raw, ["PACIENTE", "HC", "PROCEDIMIENTO", "CUPS", "EPS"])
        data = raw.iloc[header_idx + 1 :].copy().reset_index(drop=True)

        rows = []
        current_day = None
        current_name = None
        current_doc = None
        current_eps = None

        for _, r in data.iterrows():
            firsts = [self._safe_str(x) for x in r.iloc[:8].tolist()]
            if all(x == "" for x in firsts):
                continue

            day_val = self._extract_day(r.iloc[1] if len(r) > 1 else None)
            name = self._normalize_name(r.iloc[2] if len(r) > 2 else None)
            doc = self._match_id(r.iloc[3] if len(r) > 3 else None)
            proc_desc = self._normalize_name(r.iloc[4] if len(r) > 4 else None)
            cups = self._normalize_code(r.iloc[5] if len(r) > 5 else None)
            eps = self._safe_str(r.iloc[6] if len(r) > 6 else None)

            if day_val is not None:
                current_day = day_val
            if name:
                current_name = name
            if doc:
                current_doc = doc
            if eps:
                current_eps = eps

            if not proc_desc and not cups:
                continue
            if current_day is None or not current_doc:
                continue

            fecha = self._build_period_date(current_day)
            rows.append({
                "FECHA": fecha,
                "FECHA_STR": fecha.strftime("%d/%m/%Y"),
                "PACIENTE": current_name,
                "IDENTIFICACION": current_doc,
                "HC": current_doc,
                "PROCEDIMIENTO": proc_desc,
                "CUPS": cups,
                "EPS": current_eps,
                "VALOR": self._tarifa_value(cups),
                "COLUMNA": f"{current_doc}{cups}",
                "RELACION MEDICO": "RELACION MEDICO",
            })
        return pd.DataFrame(rows)

    def _parse_rel_consulta(self) -> pd.DataFrame:
        raw = pd.read_excel(self.input_path, sheet_name=self.sheet_rel_consulta_name, header=None)
        header_idx = self._find_header_idx(raw, ["DIA", "NOMBRE", "PRIMERA", "CONTROL"])
        data = raw.iloc[header_idx + 1 :].copy().reset_index(drop=True)

        rows = []
        current_day = None
        for _, r in data.iterrows():
            vals = [self._safe_str(x) for x in r.iloc[3:10].tolist()]
            if all(v == "" for v in vals):
                current_day = None
                continue

            day_val = self._extract_day(r.iloc[3] if len(r) > 3 else None)
            if day_val is not None:
                current_day = day_val
            name = self._normalize_name(r.iloc[4] if len(r) > 4 else None)
            doc = self._match_id(r.iloc[5] if len(r) > 5 else None)
            primera = self._safe_str(r.iloc[6] if len(r) > 6 else None)
            control = self._safe_str(r.iloc[7] if len(r) > 7 else None)
            prepagada = self._safe_str(r.iloc[8] if len(r) > 8 else None)

            if not name and not doc:
                continue
            if current_day is None or not doc:
                continue

            fecha = self._build_period_date(current_day)
            is_prepagada = prepagada != ""
            if is_prepagada:
                code = self.PROC_CONTROL if control else self.PROC_PRIMERA
                valor = float(self._valor_fijo("PREPAGADA"))
            elif control:
                code = self.PROC_CONTROL
                valor = self._tarifa_value(code)
            else:
                code = self.PROC_PRIMERA
                valor = self._tarifa_value(code)

            rows.append({
                "FECHA": fecha,
                "FECHA_STR": fecha.strftime("%d/%m/%Y"),
                "PACIENTE": name,
                "IDENTIFICACION": doc,
                "PRIMERA": primera,
                "CONTROL": control,
                "PREPAGADA": prepagada,
                "CODIGO": code,
                "PROCEDIMIENTO": self._tarifa_desc(code),
                "VALOR": valor,
                "ES_PREPAGADA": is_prepagada,
                "COLUMNA": f"{doc}{fecha.strftime('%d/%m/%Y')}",
                "RELACION MEDICO": "RELACION MEDICO",
            })
        return pd.DataFrame(rows)

    def _parse_rel_interconsulta(self) -> pd.DataFrame:
        raw = pd.read_excel(self.input_path, sheet_name=self.sheet_rel_inter_name, header=None)
        header_idx = self._find_header_idx(raw, ["DIA", "NOMBRE", "HISTORIA"])

        # En algunos formatos de Pediatría la hoja INTERCONSULTA viene con
        # las columnas corridas: DIA en C, N° HISTORIA en D y NOMBRE en E.
        # Antes el código asumía posiciones fijas D/E/F, por eso la relación
        # quedaba vacía. Aquí se detectan las columnas desde el encabezado.
        header_vals = [self._clean_col_name(v).upper() for v in raw.iloc[header_idx].tolist()]

        def find_idx(aliases):
            for i, value in enumerate(header_vals):
                for alias in aliases:
                    alias_u = self._clean_col_name(alias).upper()
                    if value == alias_u or alias_u in value:
                        return i
            return None

        idx_dia = find_idx(["DIA", "DÍA", "FECHA"])
        idx_doc = find_idx(["N° HISTORIA", "N HISTORIA", "HISTORIA", "HC", "DOCUMENTO", "CEDULA", "CÉDULA"])
        idx_nom = find_idx(["NOMBRE", "PACIENTE"])

        # Fallback compatible con el formato anterior.
        if idx_dia is None:
            idx_dia = 3
        if idx_nom is None:
            idx_nom = 4
        if idx_doc is None:
            idx_doc = 5

        data = raw.iloc[header_idx + 1 :].copy().reset_index(drop=True)
        rows = []
        for _, r in data.iterrows():
            day_val = self._extract_day(r.iloc[idx_dia] if len(r) > idx_dia else None)
            name = self._normalize_name(r.iloc[idx_nom] if len(r) > idx_nom else None)
            doc = self._match_id(r.iloc[idx_doc] if len(r) > idx_doc else None)

            if day_val is None and not name and not doc:
                continue
            if day_val is None or not doc:
                continue

            fecha = self._build_period_date(day_val)
            rows.append({
                "FECHA": fecha,
                "FECHA_STR": fecha.strftime("%d/%m/%Y"),
                "PACIENTE": name,
                "IDENTIFICACION": doc,
                "CODIGO": self.PROC_INTERCONS,
                "PROCEDIMIENTO": self._tarifa_desc(self.PROC_INTERCONS),
                "VALOR": self._tarifa_value(self.PROC_INTERCONS),
                "COLUMNA": f"{doc}{fecha.strftime('%d/%m/%Y')}",
                "RELACION MEDICO": "RELACION MEDICO",
            })
        return pd.DataFrame(rows)

    # =========================================================
    # PRES Y SALIDAS
    # =========================================================

    def build_pre(self):
        self._log("Construyendo PRE y hojas finales...")
        self.df_pre_proc, self.df_out_proc = self._build_pre_procedimientos()
        self.df_comprobante = self._build_comprobante()
        self._apply_comprobante_to_procedimientos()
        self.df_pre_cons, self.df_out_cons = self._build_pre_consultas()
        self.df_pre_inter, self.df_out_inter = self._build_pre_interconsultas()
        self.df_total = self._build_total()
        self._append_totals_to_outputs()

    def _main_base_for_prestacion(self, codes: List[str], use_code_date: bool = False) -> pd.DataFrame:
        base = self.df_sheet2.copy()
        proc_col = self.colmap_main["codigo_procedimiento"]
        fecha_col = self.colmap_main["fecha_servicio"]
        doc_col = self.colmap_main["identificacion"]
        name_col = self.colmap_main["nombre"]
        saldo_col = self.colmap_main["saldo"]

        base["CODIGO PROCEDIMIENTO"] = base[proc_col].apply(self._normalize_code)
        base["IDENTIFICACION PACIENTE"] = base[doc_col].apply(self._match_id)
        base["NOMBRE PACIENTE"] = base[name_col].apply(self._normalize_name)
        base["FECHA DEL SERVICIO"] = pd.to_datetime(base[fecha_col], errors="coerce").dt.normalize()
        base["FECHA SERVICIO STR"] = base["FECHA DEL SERVICIO"].dt.strftime("%d/%m/%Y")
        base["SALDO NUM"] = pd.to_numeric(base[saldo_col], errors="coerce").fillna(0)

        if codes:
            base = base[base["CODIGO PROCEDIMIENTO"].isin([self._normalize_code(x) for x in codes])].copy()

        if use_code_date:
            base["_REL_KEY"] = base["IDENTIFICACION PACIENTE"] + base["FECHA SERVICIO STR"]
        else:
            base["_REL_KEY"] = base["IDENTIFICACION PACIENTE"] + base["CODIGO PROCEDIMIENTO"]
        return base

    def _build_pre_procedimientos(self):
        base = self._main_base_for_prestacion([], use_code_date=False)
        consult_codes = {self.PROC_PRIMERA, self.PROC_CONTROL, self.PROC_INTERCONS}
        base = base[~base["CODIGO PROCEDIMIENTO"].isin(consult_codes)].copy()
        rel = self.df_rel_cirugia.copy()
        if rel.empty:
            return pd.DataFrame(), pd.DataFrame()

        base_ordered = self._add_match_order_base(base)
        rel_ordered = self._add_match_order_rel(rel)

        rel_matches = rel_ordered[["_MATCH_KEY", "_MATCH_ORD"]].copy()
        rel_matches["_MATCHED_RELACION"] = True

        matched = base_ordered.merge(
            rel_matches,
            on=["_MATCH_KEY", "_MATCH_ORD"],
            how="left",
        )
        matched["COLUMNA AUXILIAR"] = matched["_REL_KEY"]
        matched["RELACION MEDICO"] = matched["_MATCHED_RELACION"].apply(
            lambda x: "RELACION MEDICO" if bool(x) else ""
        )
        matched["PREAUTORIZACION"] = "PREAUTORIZACION"
        matched.drop(columns=["_MATCHED_RELACION"], inplace=True, errors="ignore")

        rel_out = rel_ordered.merge(
            matched[["_MATCH_KEY", "_MATCH_ORD", "SALDO NUM"]].rename(
                columns={"SALDO NUM": "SALDO_PRE"}
            ),
            on=["_MATCH_KEY", "_MATCH_ORD"],
            how="left",
        )
        rel_out = rel_out.sort_values("_REL_ORIGINAL_ORDER").reset_index(drop=True)
        matched = matched.sort_values("_source_row_id").reset_index(drop=True)

        cols = matched.columns.tolist()
        move_cols = ["COLUMNA AUXILIAR", "RELACION MEDICO", "PREAUTORIZACION"]
        if "PROCEDIMIENTO" in cols:
            cols = [c for c in cols if c not in move_cols]
            pos = cols.index("PROCEDIMIENTO") + 1
            cols[pos:pos] = move_cols
            matched = matched[cols]

        self.df_pre = matched.copy()

        rel_out["PREAUTORIZACION"] = rel_out["SALDO_PRE"].apply(
            lambda x: "PREAUTORIZACION" if pd.notna(x) else ""
        )
        rel_out["VALOR CLINICA"] = rel_out["VALOR"]

        # Si no está en PREAUTORIZACION, de momento queda en 0 hasta respuesta de facturación
        rel_out.loc[
            rel_out["PREAUTORIZACION"].astype(str).ne("PREAUTORIZACION"),
            "VALOR CLINICA"
        ] = 0

        rel_out = rel_out[
            [
                "FECHA_STR",
                "PACIENTE",
                "HC",
                "PROCEDIMIENTO",
                "CUPS",
                "EPS",
                "VALOR",
                "VALOR CLINICA",
                "COLUMNA",
                "RELACION MEDICO",
                "PREAUTORIZACION",
            ]
        ].copy()
        rel_out.columns = [
            "FECHA",
            "PACIENTE",
            "HC",
            "PROCEDIMIENTO",
            "CUPS",
            "EPS",
            "VALOR",
            "VALOR CLINICA",
            "COLUMNA",
            "RELACION MEDICO",
            "PREAUTORIZACION",
        ]
        return matched, rel_out

    def _add_match_order_base(self, df: pd.DataFrame) -> pd.DataFrame:
        out = df.copy()
        out["_MATCH_KEY"] = (
            out["IDENTIFICACION PACIENTE"].astype(str).str.strip()
            + "_"
            + out["CODIGO PROCEDIMIENTO"].astype(str).str.strip()
        )
        out["_MATCH_FECHA"] = pd.to_datetime(out.get("FECHA DEL SERVICIO"), errors="coerce")
        out["_MATCH_VALOR"] = pd.to_numeric(out.get("SALDO NUM"), errors="coerce").fillna(0)
        out = out.sort_values(
            ["_MATCH_KEY", "_MATCH_VALOR", "_MATCH_FECHA", "_source_row_id"],
            ascending=[True, False, True, True],
        ).copy()
        out["_MATCH_ORD"] = out.groupby("_MATCH_KEY", dropna=False).cumcount()
        return out

    def _add_match_order_rel(self, df: pd.DataFrame) -> pd.DataFrame:
        out = df.copy().reset_index(drop=False).rename(columns={"index": "_REL_ORIGINAL_ORDER"})
        out["_MATCH_KEY"] = (
            out["IDENTIFICACION"].astype(str).str.strip()
            + "_"
            + out["CUPS"].astype(str).str.strip()
        )
        out["_MATCH_FECHA"] = pd.to_datetime(out.get("FECHA"), errors="coerce")
        out["_MATCH_VALOR"] = pd.to_numeric(out.get("VALOR"), errors="coerce").fillna(0)
        out = out.sort_values(
            ["_MATCH_KEY", "_MATCH_VALOR", "_MATCH_FECHA", "_REL_ORIGINAL_ORDER"],
            ascending=[True, False, True, True],
        ).copy()
        out["_MATCH_ORD"] = out.groupby("_MATCH_KEY", dropna=False).cumcount()
        return out

    def _build_pre_consultas(self):
        base = self._main_base_for_prestacion([self.PROC_PRIMERA, self.PROC_CONTROL], use_code_date=True)
        rel = self.df_rel_consulta.copy()
        if rel.empty:
            return pd.DataFrame(), pd.DataFrame()

        rel_keys = set(rel["COLUMNA"].astype(str))
        # ==================================================
# PACIENTES EN RELACION MEDICO
# ==================================================

        matched = base[
            base["_REL_KEY"].isin(rel_keys)
        ].copy()

        matched["COLUMNA AUXILIAR"] = matched["_REL_KEY"]

        matched["RELACION MEDICO"] = "RELACION MEDICO"

        matched["PREAUTORIZACION"] = "PREAUTORIZACION"
        control_keys = set(
            rel.loc[rel["CONTROL"].apply(self._is_marked_x), "COLUMNA"].astype(str)
        )
        matched.loc[
            matched["COLUMNA AUXILIAR"].astype(str).isin(control_keys),
            "PREAUTORIZACION"
        ] = ""


        # ==================================================
        # PACIENTES FACTURADOS
        # NO VISTOS POR EL MEDICO
        # ==================================================

        unmatched = base[
            ~base["_REL_KEY"].isin(rel_keys)
        ].copy()

        unmatched["COLUMNA AUXILIAR"] = unmatched["_REL_KEY"]

        unmatched["RELACION MEDICO"] = ""

        unmatched["PREAUTORIZACION"] = "PREAUTORIZACION"


        # ==================================================
        # UNIR TODO
        # ==================================================

        matched = pd.concat(
            [matched, unmatched],
            ignore_index=True
        )
        

        cols = matched.columns.tolist()
        move_cols = ["COLUMNA AUXILIAR", "RELACION MEDICO", "PREAUTORIZACION"]
        if "PROCEDIMIENTO" in cols:
            cols = [c for c in cols if c not in move_cols]
            pos = cols.index("PROCEDIMIENTO") + 1
            cols[pos:pos] = move_cols
            matched = matched[cols]

        rel_out = rel.merge(
            matched[["COLUMNA AUXILIAR", "SALDO NUM"]].rename(
                columns={"COLUMNA AUXILIAR": "COLUMNA", "SALDO NUM": "SALDO_PRE"}
            ),
            on="COLUMNA",
            how="left",
        )

        rel_out["PREAUTORIZACION"] = rel_out["SALDO_PRE"].apply(
            lambda x: "PREAUTORIZACION" if pd.notna(x) else ""
        )
        rel_out["OBSERVACION"] = ""
        control_mask = rel_out["CONTROL"].apply(self._is_marked_x)
        rel_out.loc[control_mask, "PREAUTORIZACION"] = ""
        rel_out["VALOR"] = pd.to_numeric(rel_out["VALOR"], errors="coerce").fillna(0)

        rel_out.loc[rel_out["PREAUTORIZACION"].astype(str).ne("PREAUTORIZACION"), "VALOR"] = 0

        rel_out = self._apply_postop_control(rel_out, kind="consulta")

        rel_out = rel_out[
            [
                "FECHA_STR",
                "PACIENTE",
                "IDENTIFICACION",
                "PRIMERA",
                "CONTROL",
                "PREPAGADA",
                "VALOR",
                "COLUMNA",
                "RELACION MEDICO",
                "PREAUTORIZACION",
                "OBSERVACION",
            ]
        ].copy()
        rel_out.columns = [
            "DIA",
            "NOMBRE",
            "DOCUMENTO",
            "PRIMERA",
            "CONTROL",
            "PREPAGADA",
            "VALOR",
            "COLUMNA",
            "RELACION MEDICO",
            "PREAUTORIZACION",
            "OBSERVACION",
        ]
        return matched, rel_out

    def _build_pre_interconsultas(self):
        base = self._main_base_for_prestacion([self.PROC_INTERCONS], use_code_date=True)
        rel = self.df_rel_inter.copy()
        if rel.empty:
            return pd.DataFrame(), pd.DataFrame()

        rel_keys = set(rel["COLUMNA"].astype(str))
        matched = base[
            base["_REL_KEY"].isin(rel_keys)
        ].copy()

        matched["COLUMNA AUXILIAR"] = matched["_REL_KEY"]

        matched["RELACION MEDICO"] = "RELACION MEDICO"

        matched["PREAUTORIZACION"] = "PREAUTORIZACION"


        # ==================================================
        # PACIENTES FACTURADOS
        # NO VISTOS POR EL MEDICO
        # ==================================================

        unmatched = base[
            ~base["_REL_KEY"].isin(rel_keys)
        ].copy()

        unmatched["COLUMNA AUXILIAR"] = unmatched["_REL_KEY"]

        unmatched["RELACION MEDICO"] = ""

        unmatched["PREAUTORIZACION"] = "PREAUTORIZACION"


        # ==================================================
        # UNIR TODO
        # ==================================================

        matched = pd.concat(
            [matched, unmatched],
            ignore_index=True
        )
        

        cols = matched.columns.tolist()
        move_cols = ["COLUMNA AUXILIAR", "RELACION MEDICO", "PREAUTORIZACION"]
        if "PROCEDIMIENTO" in cols:
            cols = [c for c in cols if c not in move_cols]
            pos = cols.index("PROCEDIMIENTO") + 1
            cols[pos:pos] = move_cols
            matched = matched[cols]

        rel_out = rel.merge(
            matched[["COLUMNA AUXILIAR", "SALDO NUM"]].rename(
                columns={"COLUMNA AUXILIAR": "COLUMNA", "SALDO NUM": "SALDO_PRE"}
            ),
            on="COLUMNA",
            how="left",
        )

        rel_out["PREAUTORIZACION"] = rel_out["SALDO_PRE"].apply(
            lambda x: "PREAUTORIZACION" if pd.notna(x) else ""
        )
        rel_out["OBSERVACION"] = ""
        rel_out["VALOR"] = pd.to_numeric(rel_out["VALOR"], errors="coerce").fillna(0)

        rel_out.loc[rel_out["PREAUTORIZACION"].astype(str).ne("PREAUTORIZACION"), "VALOR"] = 0

        rel_out = self._apply_postop_control(rel_out, kind="interconsulta")

        rel_out = rel_out[
            [
                "FECHA_STR",
                "PACIENTE",
                "IDENTIFICACION",
                "VALOR",
                "COLUMNA",
                "RELACION MEDICO",
                "PREAUTORIZACION",
                "OBSERVACION",
            ]
        ].copy()
        rel_out.columns = [
            "DIA",
            "NOMBRE",
            "N° HISTORIA",
            "VALOR",
            "COLUMNA AUXILIAR",
            "RELACION MEDICO",
            "PREAUTORIZACION",
            "OBSERVACION",
        ]
        return matched, rel_out

    # =========================================================
    # COMPROBANTE / MULTIPROCEDIMIENTO
    # =========================================================

    def _build_comprobante(self) -> pd.DataFrame:
        columns = [
            "CODIGO PROCEDIMIENTO", "NOMBRE PROCEDIMIENTO", "FECHA SERVICIO", "VALOR",
            "PORCENTAJE", "CALCULO", "PACIENTE", "DOCUMENTO PACIENTE", "OBSERVACION"
        ]
        if self.df_rel_cirugia.empty:
            return pd.DataFrame(columns=columns)

        if self.df_out_proc is None or self.df_out_proc.empty:
            return pd.DataFrame(columns=columns)

        # Solo entran al comprobante procedimientos que estén tanto en relación como en PREAUTORIZACION.
        elegibles = self.df_out_proc[self.df_out_proc["PREAUTORIZACION"].astype(str).eq("PREAUTORIZACION")].copy()
        if elegibles.empty:
            return pd.DataFrame(columns=columns)

        elegibles["FECHA_DT"] = pd.to_datetime(elegibles["FECHA"], dayfirst=True, errors="coerce")
        elegibles["VALOR_BASE"] = pd.to_numeric(elegibles["VALOR"], errors="coerce").fillna(0)

        rows = []
        for (doc, fecha), grp in elegibles.groupby(["HC", "FECHA_DT"], dropna=False):
            grp = grp.copy()
            if pd.isna(fecha):
                continue

            grp = grp.sort_values(["VALOR_BASE", "CUPS"], ascending=[False, True]).reset_index(drop=True)
            percentages = self._resolve_group_percentages(grp)

            for i, (_, r) in enumerate(grp.iterrows()):
                pct = percentages[i] if i < len(percentages) else 1.0
                valor = float(pd.to_numeric(r["VALOR"], errors="coerce"))
                rows.append({
                    "CODIGO PROCEDIMIENTO": r["CUPS"],
                    "NOMBRE PROCEDIMIENTO": r["PROCEDIMIENTO"],
                    "FECHA SERVICIO": pd.to_datetime(r["FECHA"], dayfirst=True, errors="coerce").strftime("%d/%m/%Y"),
                    "VALOR": valor,
                    "PORCENTAJE": pct,
                    "CALCULO": round(valor * pct, 2),
                    "PACIENTE": r["PACIENTE"],
                    "DOCUMENTO PACIENTE": r["HC"],
                    "OBSERVACION": self._comprobante_observation(grp, i, pct),
                })

        out = pd.DataFrame(rows, columns=columns)
        self._build_auditoria_match(out)
        return out



    def _apply_comprobante_to_procedimientos(self):
        """
        Aplica el CALCULO del COMPROBANTE sobre la columna VALOR CLINICA de PROCEDIMIENTOS.
        No retorna DataFrame; actualiza self.df_out_proc en memoria.
        """
        if self.df_comprobante is None or self.df_comprobante.empty:
            return

        if self.df_out_proc is None or self.df_out_proc.empty:
            return

        comp = self.df_comprobante.copy()
        proc = self.df_out_proc.copy()

        required_comp = {"DOCUMENTO PACIENTE", "CODIGO PROCEDIMIENTO", "CALCULO"}
        required_proc = {"HC", "CUPS"}
        if not required_comp.issubset(set(comp.columns)):
            return
        if not required_proc.issubset(set(proc.columns)):
            return

        comp["_CKEY"] = (
            comp["DOCUMENTO PACIENTE"].astype(str).str.strip()
            + comp["CODIGO PROCEDIMIENTO"].astype(str).str.strip()
        )
        comp["_CORD"] = comp.groupby("_CKEY", dropna=False).cumcount()

        proc["_CKEY"] = (
            proc["HC"].astype(str).str.strip()
            + proc["CUPS"].astype(str).str.strip()
        )
        proc["_CORD"] = proc.groupby("_CKEY", dropna=False).cumcount()

        comp = comp[["_CKEY", "_CORD", "CALCULO"]]
        proc = proc.merge(comp, on=["_CKEY", "_CORD"], how="left")

        if "VALOR CLINICA" not in proc.columns:
            proc["VALOR CLINICA"] = proc["VALOR"]

        proc["VALOR CLINICA"] = pd.to_numeric(proc["CALCULO"], errors="coerce").fillna(
            pd.to_numeric(proc["VALOR CLINICA"], errors="coerce")
        )

        proc.drop(columns=["_CKEY", "_CORD", "CALCULO"], inplace=True, errors="ignore")
        self.df_out_proc = proc

    def _build_auditoria_match(self, comprobante: pd.DataFrame):
        rel = self.df_rel_cirugia.copy() if self.df_rel_cirugia is not None else pd.DataFrame()
        base = self.df_sheet2.copy() if self.df_sheet2 is not None else pd.DataFrame()
        hosvi = self.df_hosvi.copy() if self.df_hosvi is not None else pd.DataFrame()
        comp = comprobante.copy() if comprobante is not None else pd.DataFrame()

        columns = [
            "Documento",
            "Paciente",
            "CUPS",
            "Procedimiento",
            "Cantidad relación",
            "Cantidad Sheet0",
            "Cantidad Hosvi",
            "Cantidad final comprobante",
            "Estado",
        ]
        if rel.empty:
            self.df_auditoria_match = pd.DataFrame(columns=columns)
            return

        rel["_AUD_KEY"] = rel["IDENTIFICACION"].astype(str).str.strip() + "_" + rel["CUPS"].astype(str).str.strip()
        rel_counts = rel.groupby("_AUD_KEY", dropna=False).size().rename("Cantidad relación")

        sample = (
            rel.sort_values(["IDENTIFICACION", "CUPS", "FECHA"])
            .drop_duplicates("_AUD_KEY", keep="first")
            .set_index("_AUD_KEY")
        )

        if not base.empty:
            proc_col = self.colmap_main["codigo_procedimiento"]
            doc_col = self.colmap_main["identificacion"]
            base["_AUD_KEY"] = base[doc_col].apply(self._match_id) + "_" + base[proc_col].apply(self._normalize_code)
            base_counts = base.groupby("_AUD_KEY", dropna=False).size().rename("Cantidad Sheet0")
        else:
            base_counts = pd.Series(dtype=int, name="Cantidad Sheet0")

        if not hosvi.empty and {"_DOC", "_PROC"}.issubset(set(hosvi.columns)):
            hosvi["_AUD_KEY"] = hosvi["_DOC"].astype(str).str.strip() + "_" + hosvi["_PROC"].astype(str).str.strip()
            hosvi_counts = hosvi.groupby("_AUD_KEY", dropna=False).size().rename("Cantidad Hosvi")
        else:
            hosvi_counts = pd.Series(dtype=int, name="Cantidad Hosvi")

        if not comp.empty:
            comp["_AUD_KEY"] = (
                comp["DOCUMENTO PACIENTE"].astype(str).str.strip()
                + "_"
                + comp["CODIGO PROCEDIMIENTO"].astype(str).str.strip()
            )
            comp_counts = comp.groupby("_AUD_KEY", dropna=False).size().rename("Cantidad final comprobante")
        else:
            comp_counts = pd.Series(dtype=int, name="Cantidad final comprobante")

        audit = pd.concat([rel_counts, base_counts, hosvi_counts, comp_counts], axis=1).fillna(0)
        audit = audit.astype({
            "Cantidad relación": int,
            "Cantidad Sheet0": int,
            "Cantidad Hosvi": int,
            "Cantidad final comprobante": int,
        })
        audit = audit.join(sample[["IDENTIFICACION", "PACIENTE", "CUPS", "PROCEDIMIENTO"]], how="left")

        def estado(row):
            if row["Cantidad Sheet0"] == 0:
                return "NO_ENCONTRADO_EN_SHEET0"
            if row["Cantidad Hosvi"] == 0:
                return "NO_ENCONTRADO_EN_HOSVI"
            if row["Cantidad final comprobante"] < row["Cantidad relación"]:
                return "FALTANTE_EN_COMPROBANTE"
            if max(row["Cantidad relación"], row["Cantidad Sheet0"], row["Cantidad Hosvi"]) > 1:
                return "DUPLICADO_CORREGIDO"
            return "OK"

        audit["Estado"] = audit.apply(estado, axis=1)
        faltantes = audit[audit["Estado"].astype(str).eq("FALTANTE_EN_COMPROBANTE")]
        if not faltantes.empty:
            self._log("Procedimientos encontrados en relación médica pero ausentes en comprobante:")
            for _, r in faltantes.iterrows():
                self._log(
                    f"{self._safe_str(r.get('IDENTIFICACION'))} | "
                    f"{self._safe_str(r.get('PACIENTE'))} | "
                    f"{self._safe_str(r.get('CUPS'))} | "
                    f"{self._safe_str(r.get('PROCEDIMIENTO'))}"
                )

        audit = audit.reset_index(drop=True)
        audit = audit.rename(columns={
            "IDENTIFICACION": "Documento",
            "PACIENTE": "Paciente",
            "PROCEDIMIENTO": "Procedimiento",
        })
        self.df_auditoria_match = audit[columns].copy()

    def _export_auditoria_match(self):
        if self.df_auditoria_match is None or self.df_auditoria_match.empty:
            return
        output_dir = Path(self.output_path).parent
        audit_path = output_dir / "auditoria_match.xlsx"
        with pd.ExcelWriter(audit_path, engine="openpyxl") as writer:
            self.df_auditoria_match.to_excel(writer, sheet_name="AUDITORIA MATCH", index=False)

    def _resolve_group_percentages(self, grp: pd.DataFrame) -> List[float]:
        if len(grp) <= 1:
            return [1.0] * len(grp)

        grp = grp.copy()
        grp["VALOR_BASE"] = pd.to_numeric(grp.get("VALOR_BASE", grp["VALOR"]), errors="coerce").fillna(0)
        grp["VIA"] = grp.apply(
            lambda r: self._infer_via(self._tarifa_desc(r["CUPS"]) or r["PROCEDIMIENTO"]),
            axis=1,
        )

        # Procedimiento principal = mayor valor, siempre al 100%
        principal_idx = grp["VALOR_BASE"].astype(float).idxmax()
        principal_via = self._safe_str(grp.loc[principal_idx, "VIA"])

        percentages_by_idx = {principal_idx: 1.0}
        for idx, row in grp.iterrows():
            if idx == principal_idx:
                continue
            via = self._safe_str(row["VIA"])
            percentages_by_idx[idx] = 0.6 if principal_via and via and via == principal_via else 0.7

        return [percentages_by_idx[idx] for idx in grp.index]

    def _comprobante_observation(self, grp: pd.DataFrame, idx: int, pct: float) -> str:
        if len(grp) == 1:
            return "PROCEDIMIENTO UNICO: se liquida al 100% del tarifario."

        grp_tmp = grp.copy()
        grp_tmp["VALOR_BASE"] = pd.to_numeric(grp_tmp.get("VALOR_BASE", grp_tmp["VALOR"]), errors="coerce").fillna(0)
        principal_idx = grp_tmp["VALOR_BASE"].astype(float).idxmax()

        if grp.index[idx] == principal_idx:
            return "PROCEDIMIENTO PRINCIPAL DEL ACTO QUIRURGICO."

        via0 = self._infer_via(self._tarifa_desc(grp_tmp.loc[principal_idx, "CUPS"]) or grp_tmp.loc[principal_idx, "PROCEDIMIENTO"])
        viai = self._infer_via(self._tarifa_desc(grp.iloc[idx]["CUPS"]) or grp.iloc[idx]["PROCEDIMIENTO"])
        if via0 and viai and via0 == viai and abs(pct - 0.6) < 0.0001:
            return "MULTIPROCEDIMIENTO IGUAL VIA: se liquida al 60%."
        if abs(pct - 0.7) < 0.0001:
            return "MULTIPROCEDIMIENTO DIFERENTE VIA: se liquida al 70%."
        return "LIQUIDADO SEGUN REGLA DE MULTIPROCEDIMIENTO."

    # =========================================================
    # PENDIENTES / OBSERVACION
    # =========================================================

    def build_pendientes(self):
        self._log("Construyendo PENDIENTES X FACT...")
        rows: List[Dict[str, object]] = []

        rows.extend(self._build_pend_section("PROCEDIMIENTOS", self.df_rel_cirugia, self.df_out_proc, is_proc=True))
        rows.extend(self._build_pend_section("CONSULTAS", self.df_rel_consulta, self.df_out_cons, is_proc=False))
        rows.extend(self._build_pend_section("INTERCONSULTAS", self.df_rel_inter, self.df_out_inter, is_proc=False, is_inter=True))
        self.df_pendientes = pd.DataFrame(rows)

    def _build_pend_section(self, title: str, rel_df: pd.DataFrame, out_df: pd.DataFrame, is_proc: bool = False, is_inter: bool = False) -> List[Dict[str, object]]:
        rows = [{"TIPO": "TITLE", "A": f"PENDIENTES X FACT {title}"}, {"TIPO": "BLANK"}]
        if is_proc:
            rows.append({"TIPO": "HEADER", "A": "FECHA SERVICIO", "B": "NOMBRE PACIENTE", "C": "IDENTIFICACION", "D": "NOMBRE PROCEDIMIENTO", "E": "CODIGO PRO", "F": "OBSERVACION"})
        else:
            rows.append({"TIPO": "HEADER", "A": "FECHA SERVICIO", "B": "NOMBRE PACIENTE", "C": "IDENTIFICACION", "D": "OBSERVACION"})

        if rel_df is not None and not rel_df.empty:
            matched_keys = set()
            blocked_keys = set()
            if out_df is not None and not out_df.empty:
                col_key = "COLUMNA" if "COLUMNA" in out_df.columns else "COLUMNA AUXILIAR"
                matched_keys = set(out_df.loc[out_df["PREAUTORIZACION"].astype(str).eq("PREAUTORIZACION"), col_key].astype(str).tolist()) if col_key in out_df.columns else set()
                if "OBSERVACION" in out_df.columns and col_key in out_df.columns:
                    blocked_keys = set(out_df.loc[out_df["OBSERVACION"].astype(str).str.contains("CONTROL POSTOPERATORIO", case=False, na=False), col_key].astype(str).tolist())

            for _, r in rel_df.iterrows():
                key = r["COLUMNA"]
                if key in matched_keys or key in blocked_keys:
                    continue
                if not is_proc and not is_inter and not self._is_pending_consulta_row(r):
                    continue
                if is_proc:
                    rows.append({"TIPO": "DATA", "A": r["FECHA_STR"], "B": r["PACIENTE"], "C": r["IDENTIFICACION"], "D": r["PROCEDIMIENTO"], "E": r["CUPS"], "F": "NO SE ENCUENTRA EN PREAUTORIZACION."})
                else:
                    rows.append({"TIPO": "DATA", "A": r["FECHA_STR"], "B": r["PACIENTE"], "C": r["IDENTIFICACION"], "D": "NO SE ENCUENTRA EN PREAUTORIZACION."})

        rows.extend([{"TIPO": "BLANK"}, {"TIPO": "BLANK"}])
        return rows

    def build_observacion(self):
        obs = []
        for df, origen in [(self.df_out_cons, "CONSULTA"), (self.df_out_inter, "INTERCONSULTA")]:
            if df is None or df.empty or "OBSERVACION" not in df.columns:
                continue
            for _, r in df[df["OBSERVACION"].astype(str).str.strip() != ""].iterrows():
                obs.append({
                    "ORIGEN": origen,
                    "FECHA": r.iloc[0],
                    "PACIENTE": r.iloc[1],
                    "IDENTIFICACION": r.iloc[2],
                    "OBSERVACION": r["OBSERVACION"],
                })
        self.df_observacion = pd.DataFrame(obs)

    # =========================================================
    # TOTAL
    # =========================================================

    def _build_total(self) -> pd.DataFrame:
        proc_rel = float(pd.to_numeric(self.df_out_proc.get("VALOR CLINICA", pd.Series(dtype=float)), errors="coerce").fillna(0).sum()) if not self.df_out_proc.empty else 0.0
        cons_rel = float(pd.to_numeric(self.df_out_cons.get("VALOR", pd.Series(dtype=float)), errors="coerce").fillna(0).sum()) if not self.df_out_cons.empty else 0.0
        inter_rel = float(pd.to_numeric(self.df_out_inter.get("VALOR", pd.Series(dtype=float)), errors="coerce").fillna(0).sum()) if not self.df_out_inter.empty else 0.0

        data = [
            ["CONCEPTO", "VALOR"],
            ["PROCEDIMIENTOS", proc_rel],
            ["CONSULTAS", cons_rel],
            ["INTERCONSULTAS", inter_rel],
            ["TOTAL GENERAL", proc_rel + cons_rel + inter_rel],
        ]
        return pd.DataFrame(data)

    # =========================================================
    # POSTOPERATORIO
    # =========================================================

    def _apply_postop_control(self, df: pd.DataFrame, kind: str) -> pd.DataFrame:
        if df.empty or self.df_rel_cirugia.empty:
            return df
        cir = self.df_rel_cirugia[["IDENTIFICACION", "FECHA", "PROCEDIMIENTO"]].copy()
        cir = cir.sort_values(["IDENTIFICACION", "FECHA"])

        out = df.copy()
        out["FECHA"] = pd.to_datetime(out["FECHA_STR"], dayfirst=True, errors="coerce")
        for idx, row in out.iterrows():
            doc = self._match_id(row.get("IDENTIFICACION"))
            fecha_at = pd.to_datetime(row.get("FECHA"), errors="coerce")
            if not doc or pd.isna(fecha_at):
                continue

            prev = cir[(cir["IDENTIFICACION"] == doc) & (cir["FECHA"] <= fecha_at)].copy()
            if prev.empty:
                continue
            last = prev.sort_values("FECHA").iloc[-1]
            dias = int((fecha_at.normalize() - pd.to_datetime(last["FECHA"]).normalize()).days)
            if 0 <= dias <= self.POSTOP_DIAS:
                fecha_proc = pd.to_datetime(last["FECHA"]).strftime("%d/%m/%Y")
                fecha_act = fecha_at.strftime("%d/%m/%Y")
                out.at[idx, "OBSERVACION"] = (
                    f"CONTROL POSTOPERATORIO (<{self.POSTOP_DIAS} días) - NO SE LIQUIDA "
                    f"(Proc: {fecha_proc} | Atención: {fecha_act})"
                )
                out.at[idx, "VALOR"] = 0
        out.drop(columns=["FECHA"], inplace=True, errors="ignore")
        return out

    def _append_totals_to_outputs(self):
        def add_total_row(df: pd.DataFrame, value_col: str):
            if df is None or df.empty or value_col not in df.columns:
                return df

            out = df.copy()
            total_val = pd.to_numeric(out[value_col], errors="coerce").fillna(0).sum()

            total_row = {col: "" for col in out.columns}
            cols = list(out.columns)
            value_idx = cols.index(value_col)
            label_idx = max(0, value_idx - 1)

            total_row[cols[label_idx]] = "TOTAL"
            total_row[value_col] = round(float(total_val), 2)

            out = pd.concat([out, pd.DataFrame([total_row])], ignore_index=True)
            return out

        self.df_out_proc = add_total_row(self.df_out_proc, "VALOR CLINICA")
        self.df_out_cons = add_total_row(self.df_out_cons, "VALOR")
        self.df_out_inter = add_total_row(self.df_out_inter, "VALOR")

    # =========================================================
    # EXPORT
    # =========================================================

    def _prepare_output_df(self, df: Optional[pd.DataFrame]) -> pd.DataFrame:
        if df is None:
            return pd.DataFrame()
        if isinstance(df, pd.DataFrame):
            out = df.copy()
        else:
            return pd.DataFrame(df)

        if out.empty:
            return out

        for col in out.columns:
            if pd.api.types.is_datetime64_any_dtype(out[col]):
                out[col] = out[col].dt.strftime("%d/%m/%Y")
            elif str(col).upper() in {"FECHA", "FECHA_STR", "DIA"}:
                converted = pd.to_datetime(out[col], errors="coerce", dayfirst=True)
                mask = converted.notna()
                if mask.any():
                    out.loc[mask, col] = converted.loc[mask].dt.strftime("%d/%m/%Y")

        return out

    def export(self):
        self._log("Exportando archivo final de Pediatría...")
        with pd.ExcelWriter(self.output_path, engine="openpyxl") as writer:
            self._prepare_output_df(self.df_sheet2).to_excel(writer, sheet_name=self.OUT_SHEET2, index=False)
            self._prepare_output_df(self.df_anulados).to_excel(writer, sheet_name=self.OUT_ANULADOS, index=False)
            self._prepare_output_df(self.df_duplicados).to_excel(writer, sheet_name=self.OUT_DUPLICADOS, index=False)

            self._prepare_output_df(self.df_pre_proc).to_excel(writer, sheet_name=self.OUT_PRE_PROC, index=False)
            self._prepare_output_df(self.df_comprobante).to_excel(writer, sheet_name=self.OUT_COMPROBANTE, index=False)
            self._prepare_output_df(self.df_out_proc).to_excel(writer, sheet_name=self.OUT_PROC, index=False)

            self._prepare_output_df(self.df_pre_cons).to_excel(writer, sheet_name=self.OUT_PRE_CONS, index=False)
            self._prepare_output_df(self.df_out_cons).to_excel(writer, sheet_name=self.OUT_CONS, index=False)

            self._prepare_output_df(self.df_pre_inter).to_excel(writer, sheet_name=self.OUT_PRE_INTER, index=False)
            self._prepare_output_df(self.df_out_inter).to_excel(writer, sheet_name=self.OUT_INTER, index=False)

            self._write_pendientes(writer)
            

            wb = writer.book
            for name in [
                self.OUT_SHEET2,
                self.OUT_ANULADOS,
                self.OUT_DUPLICADOS,
                self.OUT_PRE_PROC,
                self.OUT_COMPROBANTE,
                self.OUT_PROC,
                self.OUT_PRE_CONS,
                self.OUT_CONS,
                self.OUT_PRE_INTER,
                self.OUT_INTER,
            ]:
                if name in wb.sheetnames:
                    self._apply_standard_style(wb[name])

            for name in [self.OUT_PRE_PROC, self.OUT_PRE_CONS, self.OUT_PRE_INTER]:
                if name in wb.sheetnames:
                    self._hide_technical_pre_columns(wb[name])

            if self.OUT_PRE_CONS in wb.sheetnames:
                self._highlight_pre_consulta_control(wb[self.OUT_PRE_CONS])

            if self.OUT_PEND in wb.sheetnames:
                self._apply_pendientes_style(wb[self.OUT_PEND])
            self._append_summary_boxes(wb[self.OUT_PROC], "proc")
            self._append_summary_boxes(wb[self.OUT_CONS], "cons")
            self._append_summary_boxes(wb[self.OUT_INTER], "inter")

            # La hoja original de Hosvital (Sheet0) va primero y sin modificar.
            self._agregar_hoja_original(wb)

        self._export_auditoria_match()

    def _write_pendientes(self, writer):
        if self.df_pendientes is None or self.df_pendientes.empty:
            pd.DataFrame().to_excel(writer, sheet_name=self.OUT_PEND, index=False)
            return

        rows_out = []
        current_section = ""

        for _, row in self.df_pendientes.iterrows():
            tipo = self._safe_str(row.get("TIPO")).upper()

            if tipo == "TITLE":
                titulo = self._safe_str(row.get("A"))
                current_section = titulo.upper()
                rows_out.append([titulo, "", "", "", "", ""])
                continue

            if tipo == "BLANK":
                rows_out.append(["", "", "", "", "", ""])
                continue

            if tipo == "HEADER":
                if "PROCEDIMIENTOS" in current_section:
                    rows_out.append([
                        "FECHA SERVICIO",
                        "NOMBRE PACIENTE",
                        "IDENTIFICACION",
                        "NOMBRE PROCEDIMIENTO",
                        "CODIGO PRO",
                        "OBSERVACION",
                    ])
                else:
                    rows_out.append([
                        "FECHA SERVICIO",
                        "NOMBRE PACIENTE",
                        "IDENTIFICACION",
                        "OBSERVACION",
                        "",
                        "",
                    ])
                continue

            if tipo == "DATA":
                if "PROCEDIMIENTOS" in current_section:
                    rows_out.append([
                        self._safe_str(row.get("A")),
                        self._safe_str(row.get("B")),
                        self._safe_str(row.get("C")),
                        self._safe_str(row.get("D")),
                        self._safe_str(row.get("E")),
                        self._safe_str(row.get("F")),
                    ])
                else:
                    rows_out.append([
                        self._safe_str(row.get("A")),
                        self._safe_str(row.get("B")),
                        self._safe_str(row.get("C")),
                        self._safe_str(row.get("D")),
                        "",
                        "",
                    ])

        export_df = pd.DataFrame(rows_out, columns=["A", "B", "C", "D", "E", "F"])
        export_df.to_excel(writer, sheet_name=self.OUT_PEND, index=False, header=False)

    def _count_nonempty_rows(self, df: Optional[pd.DataFrame], anchor_cols: List[str]) -> int:
        if df is None or df.empty:
            return 0

        tmp = df.copy()
        existing = [c for c in anchor_cols if c in tmp.columns]
        if not existing:
            return int(len(tmp))

        mask = pd.Series(False, index=tmp.index)
        for col in existing:
            mask = mask | tmp[col].apply(lambda x: self._safe_str(x) != "")

        return int(mask.sum())

    def _summary_values(self, kind: str) -> Dict[str, int]:
        if kind == "proc":
            rel_total = self._count_nonempty_rows(
                self.df_rel_cirugia,
                ["PACIENTE", "IDENTIFICACION", "CUPS"]
            )

            if self.df_out_proc is not None and not self.df_out_proc.empty:
                pre_mask = self.df_out_proc["PREAUTORIZACION"].astype(str).eq("PREAUTORIZACION")
                pre_total = self._count_nonempty_rows(
                    self.df_out_proc.loc[pre_mask].copy(),
                    ["PACIENTE", "HC", "CUPS"]
                )
            else:
                pre_total = 0

            pend_total = self._count_pendientes_section("PROCEDIMIENTOS")
            postop_total = 0

        elif kind == "cons":
            rel_total = self._count_nonempty_rows(
                self.df_rel_consulta,
                ["PACIENTE", "IDENTIFICACION", "FECHA_STR"]
            )

            if self.df_out_cons is not None and not self.df_out_cons.empty:
                postop_mask = self.df_out_cons["OBSERVACION"].astype(str).str.contains(
                    "CONTROL POSTOPERATORIO", case=False, na=False
                )

                pre_mask = (
                    self.df_out_cons["PREAUTORIZACION"].astype(str).eq("PREAUTORIZACION")
                    & ~postop_mask
                )

                pre_total = self._count_nonempty_rows(
                    self.df_out_cons.loc[pre_mask].copy(),
                    ["NOMBRE", "DOCUMENTO", "DIA"]
                )

                postop_total = self._count_nonempty_rows(
                    self.df_out_cons.loc[postop_mask].copy(),
                    ["NOMBRE", "DOCUMENTO", "DIA"]
                )
            else:
                pre_total = 0
                postop_total = 0

            pend_total = self._count_pendientes_section("CONSULTAS")

        else:
            rel_total = self._count_nonempty_rows(
                self.df_rel_inter,
                ["PACIENTE", "IDENTIFICACION", "FECHA_STR"]
            )

            if self.df_out_inter is not None and not self.df_out_inter.empty:
                postop_mask = self.df_out_inter["OBSERVACION"].astype(str).str.contains(
                    "CONTROL POSTOPERATORIO", case=False, na=False
                )

                pre_mask = (
                    self.df_out_inter["PREAUTORIZACION"].astype(str).eq("PREAUTORIZACION")
                    & ~postop_mask
                )

                pre_total = self._count_nonempty_rows(
                    self.df_out_inter.loc[pre_mask].copy(),
                    ["NOMBRE", "N° HISTORIA", "DIA"]
                )

                postop_total = self._count_nonempty_rows(
                    self.df_out_inter.loc[postop_mask].copy(),
                    ["NOMBRE", "N° HISTORIA", "DIA"]
                )
            else:
                pre_total = 0
                postop_total = 0

            pend_total = self._count_pendientes_section("INTERCONSULTAS")

        diferencia = rel_total - pre_total - pend_total - postop_total

        return {
            "RELACION MEDICO": int(rel_total),
            "PREAUTORIZACION": int(pre_total),
            "PENDIENTES X FACT": int(pend_total),
            "NO COBRADAS POR POSTOPERATORIO": int(postop_total),
            "DIFERENCIA": int(diferencia),
        }
    def _count_pendientes_section(self, section_title: str) -> int:
        if self.df_pendientes is None or self.df_pendientes.empty:
            return 0

        target = f"PENDIENTES X FACT {section_title}".strip().upper()
        current = ""
        count = 0

        for _, row in self.df_pendientes.iterrows():
            tipo = self._safe_str(row.get("TIPO")).upper()

            if tipo == "TITLE":
                current = self._safe_str(row.get("A")).strip().upper()
                continue

            if tipo != "DATA":
                continue

            if current != target:
                continue

            count += 1

        return count

    def _is_marked_x(self, value) -> bool:
        return self._safe_str(value).strip().upper() == "X"

    def _is_pending_consulta_row(self, row) -> bool:
        return self._is_marked_x(row.get("PRIMERA")) and not self._is_marked_x(row.get("CONTROL"))

    def _append_summary_boxes(self, ws, kind: str):
        summary = self._summary_values(kind)
        start_row = ws.max_row + 3
        start_col = 1
        label_fill = PatternFill("solid", fgColor="F4CCCC")
        value_fill = PatternFill("solid", fgColor="FFF2CC")
        thin = Side(style="thin", color="999999")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        ws.cell(start_row, start_col, "RESUMEN")
        ws.cell(start_row, start_col).font = Font(bold=True, color="FFFFFF")
        ws.cell(start_row, start_col).fill = PatternFill("solid", fgColor="C00000")
        ws.merge_cells(start_row=start_row, start_column=start_col, end_row=start_row, end_column=start_col + 1)

        row = start_row + 1
        for label, value in summary.items():
            ws.cell(row, start_col, label)
            ws.cell(row, start_col + 1, value)
            ws.cell(row, start_col).font = Font(bold=True)
            ws.cell(row, start_col).fill = label_fill
            ws.cell(row, start_col + 1).fill = value_fill
            ws.cell(row, start_col + 1).alignment = Alignment(horizontal="center")
            ws.cell(row, start_col).border = border
            ws.cell(row, start_col + 1).border = border
            row += 1

        ws.column_dimensions[get_column_letter(start_col)].width = max(ws.column_dimensions[get_column_letter(start_col)].width or 0, 32)
        ws.column_dimensions[get_column_letter(start_col + 1)].width = max(ws.column_dimensions[get_column_letter(start_col + 1)].width or 0, 18)

    def _hide_technical_pre_columns(self, ws):
        technical_cols = {
            "_source_row_id",
            "FECHA SERVICIO STR",
            "SALDO NUM",
            "_REL_KEY",
            "_MATCH_KEY",
            "_MATCH_FECHA",
            "_MATCH_VALOR",
            "_MATCH_ORD",
        }
        if ws.max_row < 1:
            return

        for cell in ws[1]:
            if self._safe_str(cell.value) in technical_cols:
                ws.column_dimensions[get_column_letter(cell.column)].hidden = True

    def _highlight_pre_consulta_control(self, ws):
        if self.df_rel_consulta is None or self.df_rel_consulta.empty or ws.max_row < 2:
            return

        control_keys = set(
            self.df_rel_consulta.loc[
                self.df_rel_consulta["CONTROL"].apply(self._is_marked_x),
                "COLUMNA"
            ].astype(str)
        )
        if not control_keys:
            return

        aux_col = None
        for cell in ws[1]:
            if self._safe_str(cell.value) == "COLUMNA AUXILIAR":
                aux_col = cell.column
                break

        if aux_col is None:
            return

        yellow_fill = PatternFill("solid", fgColor="FFF2CC")
        for row_idx in range(2, ws.max_row + 1):
            key = self._safe_str(ws.cell(row_idx, aux_col).value)
            if key not in control_keys:
                continue
            for cell in ws[row_idx]:
                cell.fill = yellow_fill

    def _apply_standard_style(self, ws):
        red_fill = PatternFill("solid", fgColor="FFC7CE")
        header_fill = PatternFill("solid", fgColor="D9EAD3")
        thin = Side(style="thin", color="999999")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        for row in ws.iter_rows():
            for cell in row:
                cell.border = border
                cell.alignment = Alignment(vertical="center")
        if ws.max_row >= 1:
            for c in ws[1]:
                c.font = Font(bold=True)
                c.fill = header_fill
                c.alignment = Alignment(horizontal="center")
        for col in ws.columns:
            max_len = max(len(str(c.value)) if c.value is not None else 0 for c in col)
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(max_len + 2, 12), 45)
        if ws.title in {self.OUT_PEND}:
            return
        if ws.title in {self.OUT_COMPROBANTE, self.OUT_PROC, self.OUT_CONS, self.OUT_INTER}:
            for c in ws[1]:
                c.fill = red_fill if c.value and "OBSERV" in str(c.value).upper() else header_fill

        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            is_total_row = any(self._safe_str(cell.value).upper() == "TOTAL" for cell in row)
            if is_total_row:
                for cell in row:
                    if self._safe_str(cell.value).upper() == "TOTAL" or isinstance(cell.value, (int, float)):
                        cell.font = Font(bold=True, color="FF0000")

    def _apply_pendientes_style(self, ws):
        title_fill = PatternFill("solid", fgColor="FFF2CC")   # amarillo
        header_fill = PatternFill("solid", fgColor="D9EAD3")  # verde suave
        thin = Side(style="thin", color="999999")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        max_row = ws.max_row
        max_col = 6

        for row in ws.iter_rows(min_row=1, max_row=max_row, max_col=max_col):
            for cell in row:
                cell.border = border
                cell.alignment = Alignment(vertical="center")

        for r in range(1, max_row + 1):
            vals = [self._safe_str(ws.cell(r, c).value) for c in range(1, max_col + 1)]
            nonempty = [v for v in vals if v != ""]

            if len(nonempty) == 1 and nonempty[0].upper().startswith("PENDIENTES X FACT"):
                ws.cell(r, 1).fill = title_fill
                ws.cell(r, 1).font = Font(color="FF0000", bold=True)
                continue

            first = self._safe_str(ws.cell(r, 1).value).upper()
            if first == "FECHA SERVICIO":
                for c in range(1, max_col + 1):
                    if self._safe_str(ws.cell(r, c).value) != "":
                        ws.cell(r, c).fill = header_fill
                        ws.cell(r, c).font = Font(bold=True)
                        ws.cell(r, c).alignment = Alignment(horizontal="center", vertical="center")

        widths = {
            "A": 18,
            "B": 34,
            "C": 16,
            "D": 38,
            "E": 14,
            "F": 34,
        }
        for col_letter, width in widths.items():
            ws.column_dimensions[col_letter].width = width

    # =========================================================
    # UTILIDADES
    # =========================================================

    def _find_header_idx(self, raw: pd.DataFrame, required: List[str]) -> int:
        for i in range(min(30, len(raw))):
            txt = " | ".join(self._safe_str(v).upper() for v in raw.iloc[i].tolist())
            if all(any(req in part for part in txt.split(" | ")) or req in txt for req in required):
                return i
        return 0

    def _build_period_date(self, day: int) -> pd.Timestamp:
        return pd.Timestamp(year=int(self.year), month=int(self.month), day=int(day)).normalize()

    def _extract_day(self, value) -> Optional[int]:
        if pd.isna(value):
            return None
        txt = self._safe_str(value)
        if txt == "":
            return None
        txt = txt.replace(".0", "")
        if txt.isdigit():
            day = int(txt)
            if 1 <= day <= 31:
                return day
        fecha = pd.to_datetime(value, errors="coerce", dayfirst=True)
        if pd.notna(fecha):
            return int(fecha.day)
        return None

    def _normalize_invoice(self, value) -> str:
        txt = self._safe_str(value)
        return txt.replace(".0", "").strip()

    def _normalize_code(self, value) -> str:
        txt = self._safe_str(value)
        txt = txt.replace(".0", "")
        txt = re.sub(r"[^0-9A-Za-z]", "", txt)
        return txt.strip().upper()

    def _to_number(self, value) -> float:
        if pd.isna(value):
            return 0.0
        if isinstance(value, (int, float)):
            return float(value)
        txt = str(value).strip().replace("$", "").replace(" ", "")
        if not txt:
            return 0.0
        if "," in txt and "." in txt:
            txt = txt.replace(".", "").replace(",", ".")
        else:
            txt = txt.replace(",", "")
        try:
            return float(txt)
        except Exception:
            return 0.0


    def _normalize_id(self, value) -> str:
        txt = self._safe_str(value).upper()
        txt = txt.replace(".0", "")
        txt = re.sub(r"[^A-Z0-9]", "", txt)
        return txt.strip()

    def _match_id(self, value) -> str:
        txt = self._normalize_id(value)
        digits = re.sub(r"\D", "", txt)
        return digits if digits else txt

    def _safe_str(self, value) -> str:
        if value is None:
            return ""
        try:
            if pd.isna(value):
                return ""
        except Exception:
            pass
        txt = str(value).strip()
        if txt.lower() == "nan":
            return ""
        return txt

    def _tarifa_value(self, code: str) -> float:
        code_norm = self._normalize_code(code)
        dato = self.tarifario_map.get(code_norm)
        if dato is None:
            self._registrar_sin_tarifa(code_norm)
            return 0.0
        return float(dato.get("valor", 0.0))

    def _tarifa_desc(self, code: str) -> str:
        return str(self.tarifario_map.get(self._normalize_code(code), {}).get("descripcion", ""))

    def _infer_via(self, descripcion: str) -> str:
        desc = self._normalize_name(descripcion)
        if not desc:
            return ""
        for via, patterns in self.PROCEDURE_VIA_PATTERNS:
            if any(p in desc for p in patterns):
                return via
        return ""

    # =========================================================
    # RESUMEN PARA LA PANTALLA
    # =========================================================

    def resumen_metricas(
        self,
        output_file: str,
    ) -> dict:
        registros = len(self.df_sheet2) if hasattr(self, "df_sheet2") else 0

        no_fact_cons = 0
        if hasattr(self, "df_out_cons") and not self.df_out_cons.empty:
            if "OBSERVACION" in self.df_out_cons.columns:
                no_fact_cons = int(
                    self.df_out_cons["OBSERVACION"]
                    .astype(str)
                    .str.contains("NO SE LIQUIDA|POSTOPERATORIO", case=False, na=False)
                    .sum()
                )

        no_fact_inter = 0
        if hasattr(self, "df_out_inter") and not self.df_out_inter.empty:
            if "OBSERVACION" in self.df_out_inter.columns:
                no_fact_inter = int(
                    self.df_out_inter["OBSERVACION"]
                    .astype(str)
                    .str.contains("NO SE LIQUIDA|POSTOPERATORIO", case=False, na=False)
                    .sum()
                )

        hojas_generadas = [
            "sheet(2)",
            "DUPLICADOS",
            "ANULADOS",
            getattr(self, "OUT_PRE_PROC", "PRE PROCEDIMIENTOS"),
            "COMPROBANTE",
            getattr(self, "OUT_PROC", "PROCEDIMIENTOS"),
            getattr(self, "OUT_PRE_CONS", "PRE CONSULTAS"),
            getattr(self, "OUT_CONS", "CONSULTA"),
            getattr(self, "OUT_PRE_INTER", "PRE INTERCONSULTAS"),
            getattr(self, "OUT_INTER", "INTERCONSULTAS"),
            "PENDIENTES X FACT",
        ]

        # Lo que el Historial llama "Pendientes x fact": las filas con datos de la hoja PENDIENTES X FACT
        pendientes_total = 0
        if getattr(self, "df_pendientes", None) is not None and not self.df_pendientes.empty:
            pendientes_total = int(
                self.df_pendientes["TIPO"].astype(str).eq("DATA").sum()
                if "TIPO" in self.df_pendientes.columns
                else len(self.df_pendientes)
            )

        return {
            "registros": registros,
            "no_facturables": no_fact_cons + no_fact_inter,
            "pendientes_total": pendientes_total,
            "hojas_generadas": hojas_generadas,
            "output_file_name": Path(output_file).name,
        }
