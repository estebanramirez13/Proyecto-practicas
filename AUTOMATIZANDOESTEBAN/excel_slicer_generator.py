"""Wrapper generator that writes a DataFrame to Excel, creates a table 'TB' and
optionally invokes the xlwings-based slicer creator (excel_slicer_creator.create_slicers_direct).

This module provides a minimal `generate_excel_with_slicers` function used by tests
and by the Streamlit app. It prefers a pure-Python write (openpyxl) to create the
table and then uses xlwings COM to create real slicers when requested and available.
"""
from __future__ import annotations
import logging
from dataclasses import dataclass
from pathlib import Path
import pandas as pd

logger = logging.getLogger(__name__)


@dataclass
class GenerationResult:
    success: bool
    method: str
    has_slicers: bool
    message: str
    file_path: str | Path


def generate_excel_with_slicers(df: pd.DataFrame, output_path: str | Path, enable_slicers: bool = False, table_name: str = "TB", slicer_columns: list | None = None) -> GenerationResult:
    """Crea un archivo Excel con hoja 'Digitación' y tabla 'TB'.

    Si enable_slicers=True y xlwings está disponible, intentará crear slicers reales
    usando `excel_slicer_creator.create_slicers_direct`.
    """
    outp = Path(output_path)
    try:
        df_local = pd.DataFrame(df)
    except Exception:
        return GenerationResult(False, 'none', False, 'Input no es DataFrame', str(outp))

    try:
        # 1) Escribir DataFrame a Excel usando openpyxl (cross-platform)
        try:
            with pd.ExcelWriter(outp, engine="openpyxl") as writer:
                df_local.to_excel(writer, sheet_name="Digitación", index=False)
        except Exception as e:
            logger.exception("Error escribiendo Excel con openpyxl: %s", e)
            return GenerationResult(False, 'openpyxl', False, f'Error writting Excel: {e}', str(outp))

        # 2) Crear tabla 'TB' usando openpyxl Table (displayName debe ser único en workbook)
        try:
            from openpyxl import load_workbook
            from openpyxl.worksheet.table import Table, TableStyleInfo
            from openpyxl.utils import get_column_letter

            wb = load_workbook(outp)
            if 'Digitación' not in wb.sheetnames:
                return GenerationResult(False, 'openpyxl', False, "Hoja 'Digitación' no encontrada después de escribir", str(outp))
            ws = wb['Digitación']

            n_rows = df_local.shape[0] + 1  # including header
            n_cols = df_local.shape[1]
            if n_cols == 0:
                wb.save(outp)
                return GenerationResult(False, 'openpyxl', False, 'DataFrame vacío', str(outp))

            last_col = get_column_letter(n_cols)
            ref = f"A1:{last_col}{n_rows}"
            try:
                tbl = Table(displayName=table_name, ref=ref)
            except Exception:
                # If name collides, append suffix
                import time
                tbl = Table(displayName=f"{table_name}_{int(time.time())}", ref=ref)

            style = TableStyleInfo(name="TableStyleMedium2", showFirstColumn=False,
                                   showLastColumn=False, showRowStripes=True, showColumnStripes=False)
            tbl.tableStyleInfo = style
            try:
                ws.add_table(tbl)
            except Exception:
                # Some openpyxl versions require different API
                try:
                    ws._tables.append(tbl)
                except Exception:
                    pass

            wb.save(outp)
        except Exception as e:
            logger.exception("No se pudo crear la tabla 'TB' con openpyxl: %s", e)
            # Aunque la tabla falle, el archivo puede contener los datos; devolvemos fallo parcial
            return GenerationResult(False, 'openpyxl', False, f"No se pudo crear tabla 'TB': {e}", str(outp))

        # 3) Si piden slicers, intentar crear con xlwings
        slicers_created = False
        if enable_slicers:
            try:
                import importlib
                xw_spec = importlib.util.find_spec('xlwings')
                if xw_spec is None:
                    logger.warning("xlwings no instalado; no se crearán slicers")
                    return GenerationResult(True, 'openpyxl', False, 'xlsx creado, xlwings no disponible', str(outp))

                # Llamar al creador dedicado
                try:
                    from excel_slicer_creator import create_slicers_direct
                except Exception as e:
                    logger.exception("No se pudo importar excel_slicer_creator: %s", e)
                    return GenerationResult(True, 'openpyxl', False, 'xlsx creado; excel_slicer_creator import falló', str(outp))

                # Intentar crear slicers
                success, count = create_slicers_direct(str(outp), table_name, "T+G", slicer_columns=slicer_columns)
                if success and count > 0:
                    slicers_created = True
                    return GenerationResult(True, 'xlwings', True, f'{count} slicers creados', str(outp))
                else:
                    return GenerationResult(True, 'xlwings', False, 'No se crearon slicers (falló o 0)', str(outp))

            except Exception as e:
                logger.exception("Error creando slicers con xlwings: %s", e)
                return GenerationResult(True, 'xlwings', False, f'xlsx creado; fallo al crear slicers: {e}', str(outp))

        # Si no se pidieron slicers
        return GenerationResult(True, 'openpyxl', False, 'xlsx creado (sin slicers)', str(outp))

    except Exception as e:
        logger.exception("Error inesperado en generate_excel_with_slicers: %s", e)
        return GenerationResult(False, 'none', False, f'Error inesperado: {e}', str(outp))
