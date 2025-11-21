import pandas as pd
from typing import Iterable


def ensure_columns(df: pd.DataFrame, expected_cols: Iterable[str]) -> pd.DataFrame:
    """Asegura que el DataFrame contiene las columnas esperadas; añade columnas faltantes con valores None."""
    df_out = df.copy()
    for c in expected_cols:
        if c not in df_out.columns:
            df_out[c] = None
    # Mantener el orden original de columnas + añadidas al final
    return df_out
