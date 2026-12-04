# honorarios_app/specialties/base_vistos.py

import re
from abc import ABC, abstractmethod
from datetime import date

import pandas as pd

from honorarios_app.core.hoja_original import copiar_hoja_original


class BaseVistos(ABC):
    """
    Clase base para todas las especialidades del módulo de vistos.
    Define el flujo general del procesamiento.
    """

    # Nombre de la especialidad en la base de tarifas (None = no usa valores fijos).
    NOMBRE_TARIFAS = None

    def __init__(self, input_path, output_path, progress_cb=None):
        self._almacen_tarifas = None
        self.input_path = input_path
        self.output_path = output_path
        self.progress_cb = progress_cb

        # DataFrames principales
        self.df_main = None
        self.df_relacion = None

        # Resultados intermedios
        self.df_sin_nombre = None
        self.df_duplicados = None
        self.df_anulados = None
        self.df_sheet2 = None

        # Resultados finales
        self.df_pre = None
        self.df_pendientes = None
        self.df_observacion = None

    # =========================================================
    # MÉTODO PRINCIPAL
    # =========================================================

    def process(self):
        """Ejecuta todo el flujo del módulo vistos"""
        self._log("Iniciando procesamiento...")

        self.load_data()

        self.process_sin_nombre()
        self.process_duplicados()
        self.process_anulados()

        self.build_sheet2()

        self.parse_relacion_medico()

        self.build_pre()
        self.build_pendientes()
        self.build_observacion()

        self.export()

        self._log("Proceso finalizado correctamente.")

    # =========================================================
    # MÉTODOS ABSTRACTOS (OBLIGATORIOS)
    # =========================================================

    @abstractmethod
    def load_data(self):
        """Carga los datos desde el Excel"""
        pass

    def process_sin_nombre(self):
        """Filas sin identificación o sin nombre de paciente (vacías o en blanco)."""
        id_col = self.colmap_main["identificacion"]
        nom_col = self.colmap_main["nombre"]
        mask = (
            self.df_main[id_col].isna()
            | (self.df_main[id_col].astype(str).str.strip() == "")
            | self.df_main[nom_col].isna()
            | (self.df_main[nom_col].astype(str).str.strip() == "")
        )
        self.df_sin_nombre = self.df_main.loc[mask].copy()

    @abstractmethod
    def process_duplicados(self):
        pass

    @abstractmethod
    def process_anulados(self):
        pass

    @abstractmethod
    def build_sheet2(self):
        pass

    @abstractmethod
    def parse_relacion_medico(self):
        pass

    @abstractmethod
    def build_pre(self):
        pass

    @abstractmethod
    def build_pendientes(self):
        pass

    def build_observacion(self):
        """Por defecto la especialidad no genera hoja de observaciones."""
        self.df_observacion = pd.DataFrame()

    @abstractmethod
    def export(self):
        pass

    # =========================================================
    # UTILIDADES COMUNES
    # =========================================================

    # =========================================================
    # TARIFAS FIJAS (base local)
    # =========================================================

    def _fecha_tarifa(self):
        """Fecha con la que se busca la tarifa: el mes liquidado, o hoy si no se conoce."""
        try:
            return date(int(self.year), int(self.month), 1)
        except (AttributeError, TypeError, ValueError):
            return date.today()

    def _valor_fijo(self, codigo):
        """Valor fijo vigente (p. ej. VALOR_BASE) leído de la base local de tarifas.

        Si la base no se puede leer o no tiene ese código, usa el valor inicial
        que traía el sistema y deja constancia en el log.
        """
        from honorarios_app.core import tarifas_iniciales as ini

        valor = None
        try:
            if self._almacen_tarifas is None:
                from honorarios_app.core.tarifas import AlmacenTarifas

                self._almacen_tarifas = AlmacenTarifas()
                ini.sembrar_valores_fijos(self._almacen_tarifas)
            valor = self._almacen_tarifas.valor(self.NOMBRE_TARIFAS, codigo, self._fecha_tarifa())
        except Exception as exc:  # noqa: BLE001 - la liquidación no debe caerse por la base
            self._log(f"No se pudo leer la base de tarifas ({exc}).")
        if valor is None:
            valor = ini.VALORES_FIJOS[(self.NOMBRE_TARIFAS, codigo)][1]
            self._log(f"Se usó el valor inicial de {codigo} ({valor:,.0f}) porque la base de tarifas no lo entregó.")
        # Un valor entero se entrega como entero (igual que cuando estaba en el código).
        valor = float(valor)
        return int(valor) if valor.is_integer() else valor

    def _log(self, msg):
        if self.progress_cb:
            self.progress_cb(msg)
        else:
            print(msg)

    def _validate_columns(self, df, required_columns):
        missing = [col for col in required_columns if col not in df.columns]
        if missing:
            raise ValueError(f"Faltan columnas requeridas: {missing}")

    def _safe_str(self, value):
        if pd.isna(value):
            return ""
        return str(value).strip()

    def _normalize_id(self, value):
        """Normaliza identificación del paciente"""
        if pd.isna(value):
            return ""
        return str(value).replace(".0", "").strip()

    def _to_datetime(self, value):
        try:
            return pd.to_datetime(value)
        except Exception:
            return None

    def _get_working_base_excluding(self, dfs) -> "pd.DataFrame":
        """Datos originales sin las filas ya apartadas (sin nombre, anulados, duplicados...)."""
        exclude_ids = set()
        for df in dfs:
            if df is None or df.empty:
                continue
            if "_source_row_id" in df.columns:
                exclude_ids.update(df["_source_row_id"].dropna().tolist())
        return self.df_main.loc[~self.df_main["_source_row_id"].isin(exclude_ids)].copy()

    def _prepare_output_df(self, df):
        """Tabla lista para escribir en Excel: sin las columnas técnicas (las que empiezan por "_")."""
        if df is None or df.empty:
            return pd.DataFrame()
        cols = [c for c in df.columns if not str(c).startswith("_")]
        return df[cols].copy()

    def _clean(self, df):
        return self._prepare_output_df(df)

    def _agregar_hoja_original(self, libro) -> None:
        """Pone la hoja original de Hosvital (Sheet0), sin modificar, como primera hoja de la salida."""
        copiar_hoja_original(libro, self.input_path, self.sheet_main_name)

    def _clean_col_name(self, value) -> str:
        """Encabezado limpio: espacios repetidos colapsados y sin espacios en los extremos."""
        txt = self._safe_str(value)
        txt = re.sub(r"\s+", " ", txt)
        return txt.strip()

    def _find_matching_column(self, columns, aliases):
        """Primera columna cuyo nombre es igual al alias o lo contiene (sin importar mayúsculas)."""
        normalized = {self._clean_col_name(c).upper(): c for c in columns}
        for alias in aliases:
            alias_u = self._clean_col_name(alias).upper()
            for norm, original in normalized.items():
                if alias_u == norm or alias_u in norm:
                    return original
        return None

    def _normalize_name(self, value) -> str:
        """Nombre en mayúsculas y con espacios colapsados (comparar pacientes)."""
        txt = re.sub(r"\s+", " ", self._safe_str(value).upper())
        return txt.strip()
