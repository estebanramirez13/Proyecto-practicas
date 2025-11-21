from typing import Optional
import pandas as pd
import openpyxl
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter


def update_template_with_df(workbook_path: str, df: pd.DataFrame, table_name: str = 'TB') -> None:
    """Actualiza la plantilla escribiendo el DataFrame en 'Digitación' y (re)creando la tabla 'TB'."""
    wb = openpyxl.load_workbook(workbook_path)
    if 'Digitación' in wb.sheetnames:
        ws = wb['Digitación']
    else:
        ws = wb.create_sheet('Digitación')

    # Limpiar contenido previo (simplemente sobrescribir filas usadas)
    # Escribir encabezados
    headers = list(df.columns)
    for c_idx, h in enumerate(headers, start=1):
        ws.cell(row=1, column=c_idx, value=h)

    # Escribir datos
    for r_idx, row in enumerate(df.itertuples(index=False, name=None), start=2):
        for c_idx, val in enumerate(row, start=1):
            ws.cell(row=r_idx, column=c_idx, value=val)

    n_rows = len(df) + 1
    n_cols = len(headers)
    last_col = get_column_letter(n_cols)
    ref = f"A1:{last_col}{n_rows}"

    # Quitar tabla existente con mismo nombre (si existe)
    try:
        existing = None
        for t in ws._tables:
            if t.name == table_name or t.displayName == table_name:
                existing = t
                break
        if existing:
            ws._tables.remove(existing)
    except Exception:
        pass

    tbl = Table(displayName=table_name, ref=ref)
    style = TableStyleInfo(name='TableStyleMedium2', showFirstColumn=False,
                           showLastColumn=False, showRowStripes=True, showColumnStripes=False)
    tbl.tableStyleInfo = style
    try:
        ws.add_table(tbl)
    except Exception:
        try:
            ws._tables.append(tbl)
        except Exception:
            pass

    wb.save(workbook_path)
