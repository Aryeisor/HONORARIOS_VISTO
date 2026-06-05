import pandas as pd

from honorarios_app.specialties.medicina_interna.base_mi import BaseMedicinaInterna


class ConsultorioLamarVistos(BaseMedicinaInterna):
    """
    Medicina Interna - CONSULTORIO LAMAR

    Reglas:
    - DUPLICADOS:
        1) mismo No FAC + NOMBRE PACIENTE + PROCEDIMIENTO + FECHA DEL SERVICIO.
           Si hay N filas iguales, se conserva 1 en sheet(2) y N-1 van a DUPLICADOS.
        2) además, si el mismo paciente tiene más de un procedimiento el mismo día,
           también se considera DUPLICADO aunque cambie el procedimiento.
           En ese caso se conserva el registro de MENOR VALOR y los demás van a DUPLICADOS.
    - ANULADOS: mismo No FAC + NOMBRE PACIENTE + PROCEDIMIENTO + FECHA DEL SERVICIO,
      con saldo positivo y negativo que sumen 0.
    - PRE: registros que están en sheet(2) y también en RELACION MEDICO.
    - PENDIENTES X FACT: registros que están en RELACION MEDICO y no están en sheet(2).
    - sheet(2) pero no en RELACION MEDICO: quedan fuera de PRE y fuera de PENDIENTES.
    """

    def process_anulados(self):
        self._log("Construyendo hoja ANULADOS...")

        base = self._get_working_base_excluding([self.df_sin_nombre]).copy()

        fac_col = self.colmap_main["factura"]
        nombre_col = self.colmap_main["nombre"]
        proc_col = self.colmap_main["procedimiento"]
        fecha_col = self.colmap_main["fecha_servicio"]
        saldo_col = self.colmap_main["saldo"]

        tmp = base.copy()
        tmp["_anul_fac"] = tmp[fac_col].apply(self._normalize_invoice)
        tmp["_anul_nombre"] = tmp[nombre_col].apply(self._normalize_name)
        tmp["_anul_proc"] = tmp[proc_col].apply(self._normalize_name)
        tmp["_anul_fecha"] = pd.to_datetime(tmp[fecha_col], errors="coerce").dt.normalize()
        tmp["_anul_saldo"] = pd.to_numeric(tmp[saldo_col], errors="coerce").fillna(0)

        grp = (
            tmp.groupby(
                ["_anul_fac", "_anul_nombre", "_anul_proc", "_anul_fecha"],
                dropna=False
            )["_anul_saldo"]
            .agg(total="sum", min_val="min", max_val="max", count="count")
            .reset_index()
        )

        anul_keys = grp[
            (grp["count"] >= 2)
            & (grp["total"].round(2) == 0)
            & (grp["min_val"] < 0)
            & (grp["max_val"] > 0)
        ][["_anul_fac", "_anul_nombre", "_anul_proc", "_anul_fecha"]]

        if anul_keys.empty:
            self.df_anulados = pd.DataFrame(columns=base.columns)
            return

        anul_keys["_is_anulado"] = True
        tmp = tmp.merge(
            anul_keys,
            on=["_anul_fac", "_anul_nombre", "_anul_proc", "_anul_fecha"],
            how="left",
        )

        self.df_anulados = tmp.loc[tmp["_is_anulado"] == True].copy()
        self.df_anulados = self.df_anulados.drop(
            columns=[
                "_anul_fac",
                "_anul_nombre",
                "_anul_proc",
                "_anul_fecha",
                "_anul_saldo",
                "_is_anulado",
            ],
            errors="ignore",
        )

    def process_duplicados(self):
        self._log("Construyendo hoja DUPLICADOS...")

        base = self._get_working_base_excluding([self.df_sin_nombre, self.df_anulados]).copy()

        if base.empty:
            self.df_duplicados = pd.DataFrame(columns=base.columns)
            return

        fac_col = self.colmap_main["factura"]
        nombre_col = self.colmap_main["nombre"]
        proc_col = self.colmap_main["procedimiento"]
        fecha_col = self.colmap_main["fecha_servicio"]
        saldo_col = self.colmap_main["saldo"]

        tmp = base.copy()
        tmp["_dup_fac"] = tmp[fac_col].apply(self._normalize_invoice)
        tmp["_dup_nombre"] = tmp[nombre_col].apply(self._normalize_name)
        tmp["_dup_proc"] = tmp[proc_col].apply(self._normalize_name)
        tmp["_dup_fecha"] = pd.to_datetime(tmp[fecha_col], errors="coerce").dt.normalize()
        tmp["_dup_valor"] = pd.to_numeric(tmp[saldo_col], errors="coerce").fillna(0)

        # =========================================================
        # REGLA 1:
        # Duplicado exacto por factura + paciente + procedimiento + fecha
        # Se ordena por menor valor para conservar el menor si hubiera variación.
        # =========================================================
        tmp_exact = tmp.sort_values(
            by=["_dup_fac", "_dup_nombre", "_dup_proc", "_dup_fecha", "_dup_valor"],
            ascending=[True, True, True, True, True],
            na_position="last",
        ).copy()

        exact_dup_mask = tmp_exact.duplicated(
            subset=["_dup_fac", "_dup_nombre", "_dup_proc", "_dup_fecha"],
            keep="first",
        )

        df_exact_keep = tmp_exact.loc[~exact_dup_mask].copy()
        df_exact_dup = tmp_exact.loc[exact_dup_mask].copy()

        # =========================================================
        # REGLA 2:
        # Mismo paciente + mismo día, aunque cambie el procedimiento.
        # Se conserva el de MENOR VALOR.
        # =========================================================
        df_day = df_exact_keep.sort_values(
            by=["_dup_nombre", "_dup_fecha", "_dup_valor"],
            ascending=[True, True, True],
            na_position="last",
        ).copy()

        keep_idx = df_day.groupby(
            ["_dup_nombre", "_dup_fecha"],
            dropna=False
        ).head(1).index

        df_day_keep = df_day.loc[keep_idx].copy()
        df_day_dup = df_day.drop(index=keep_idx).copy()

        # Duplicados finales = duplicados exactos + sobrantes del mismo paciente/día
        self.df_duplicados = pd.concat(
            [df_exact_dup, df_day_dup],
            ignore_index=True,
        )

        self.df_duplicados = self.df_duplicados.drop(
            columns=["_dup_fac", "_dup_nombre", "_dup_proc", "_dup_fecha", "_dup_valor"],
            errors="ignore",
        )

    def build_pre(self):
        self._log("Construyendo hoja PRE...")

        columns = [
            "NOMBRE PACIENTE",
            "IDENTIFICACION",
            "NO FACT",
            "PROCEDIMIENTO",
            "FECHA DEL SERVICIO",
            "VALOR",
        ]

        if self.df_sheet2 is None or self.df_sheet2.empty or self.df_relacion_parseada.empty:
            self.df_pre = pd.DataFrame(columns=columns)
            self.df_pre_match = pd.DataFrame()
            self.df_facturados_sin_relacion = pd.DataFrame()
            return

        id_col = self.colmap_main["identificacion"]
        nombre_col = self.colmap_main["nombre"]
        factura_col = self.colmap_main["factura"]
        proc_col = self.colmap_main["procedimiento"]
        fecha_col = self.colmap_main["fecha_servicio"]
        saldo_col = self.colmap_main["saldo"]

        base = self.df_sheet2.copy()
        base["_id_norm"] = base[id_col].apply(self._normalize_id)
        base["_name_norm"] = base[nombre_col].apply(self._normalize_name)
        base["_fecha_norm"] = pd.to_datetime(base[fecha_col], errors="coerce").dt.normalize()
        base["_base_index"] = range(len(base))

        rel = self.df_relacion_parseada.copy()
        rel["_id_norm"] = rel["DOCUMENTO"].apply(self._normalize_id)
        rel["_name_norm"] = rel["PACIENTE"].apply(self._normalize_name)
        rel["_fecha_norm"] = pd.to_datetime(rel["FECHA"], errors="coerce").dt.normalize()
        rel["_rel_index"] = range(len(rel))

        matched_by_id = rel.merge(
            base,
            on=["_id_norm", "_fecha_norm"],
            how="inner",
            suffixes=("_rel", "_base"),
        )

        unmatched_rel = rel.loc[~rel["_rel_index"].isin(matched_by_id["_rel_index"].unique())].copy()

        matched_by_name = unmatched_rel.merge(
            base,
            on=["_name_norm", "_fecha_norm"],
            how="inner",
            suffixes=("_rel", "_base"),
        )

        matched = pd.concat([matched_by_id, matched_by_name], ignore_index=True)

        if matched.empty:
            self.df_pre = pd.DataFrame(columns=columns)
            self.df_pre_match = pd.DataFrame()
        else:
            matched = matched.sort_values(["_base_index", "_rel_index"]).drop_duplicates(
                subset=["_base_index"], keep="first"
            )

            self.df_pre_match = matched[["_base_index", "_rel_index", "_id_norm", "_fecha_norm"]].copy()

            self.df_pre = pd.DataFrame(
                {
                    "NOMBRE PACIENTE": matched[nombre_col],
                    "IDENTIFICACION": matched[id_col].apply(self._normalize_id),
                    "NO FACT": matched[factura_col].apply(self._normalize_invoice),
                    "PROCEDIMIENTO": matched[proc_col].astype(str).str.strip(),
                    "FECHA DEL SERVICIO": pd.to_datetime(matched[fecha_col], errors="coerce").dt.date,
                    "VALOR": pd.to_numeric(matched[saldo_col], errors="coerce").fillna(0),
                }
            )

            self.df_pre = self.df_pre.sort_values(
                ["NOMBRE PACIENTE", "FECHA DEL SERVICIO", "NO FACT", "PROCEDIMIENTO"],
                na_position="last",
            ).reset_index(drop=True)

        matched_base_indexes = set(self.df_pre_match["_base_index"].tolist()) if not self.df_pre_match.empty else set()
        self.df_facturados_sin_relacion = base.loc[~base["_base_index"].isin(matched_base_indexes)].copy()

    def build_pendientes(self):
        self._log("Construyendo hoja PENDIENTES X FACT...")

        columns = ["FECHA", "DOCUMENTO", "PACIENTE", "EMPRESA", "OBSERVACION"]

        if self.df_relacion_parseada is None or self.df_relacion_parseada.empty:
            self.df_pendientes = pd.DataFrame(columns=columns)
            return

        matched_rel_indexes = set(self.df_pre_match["_rel_index"].tolist()) if not self.df_pre_match.empty else set()

        pendientes = self.df_relacion_parseada.copy()
        pendientes["_rel_index"] = range(len(pendientes))
        pendientes = pendientes.loc[~pendientes["_rel_index"].isin(matched_rel_indexes)].copy()

        if pendientes.empty:
            self.df_pendientes = pd.DataFrame(columns=columns)
            return

        self.df_pendientes = pd.DataFrame(
            {
                "FECHA": pd.to_datetime(pendientes["FECHA"], errors="coerce").dt.date,
                "DOCUMENTO": pendientes["DOCUMENTO"],
                "PACIENTE": pendientes["PACIENTE"],
                "EMPRESA": pendientes["EMPRESA"],
                "OBSERVACION": "",
            }
        )

        self.df_pendientes = self.df_pendientes.sort_values(
            ["PACIENTE", "FECHA", "DOCUMENTO"],
            na_position="last",
        ).reset_index(drop=True)