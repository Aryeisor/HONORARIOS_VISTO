"""Base para las especialidades con relación del médico por días (Nefrología y Neumología)."""
import re

import pandas as pd

from honorarios_app.specialties.base_vistos import BaseVistos


class BaseRelacionDiaria(BaseVistos):
    """Utilidades de columnas que comparten Nefrología y Neumología."""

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

    def _find_matching_column(self, columns, aliases):
        normalized_columns = {self._normalize_col_token(c): c for c in columns}
        for alias in aliases:
            norm = self._normalize_col_token(alias)
            if norm in normalized_columns:
                return normalized_columns[norm]
        return None

    def _count_pendientes_days(self):
        if self.df_pendientes is None or self.df_pendientes.empty:
            return 0
        return len(self.df_pendientes)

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
