import os
from typing import Iterable
import openpyxl
from openpyxl.worksheet.table import Table, TableStyleInfo


def build_template(output_path: str, headers: Iterable[str], filtros_para_builder: Iterable[str] | None = None) -> None:
    """Crea una plantilla Excel mínima con hoja 'Digitación' y tabla 'TB'."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Digitación'
    # Escribir encabezados
    for i, h in enumerate(headers, start=1):
        ws.cell(row=1, column=i, value=h)

    n_cols = max(1, len(headers))
    last_col = openpyxl.utils.get_column_letter(n_cols)
    ref = f"A1:{last_col}2"
    tbl = Table(displayName='TB', ref=ref)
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

    os.makedirs(os.path.dirname(output_path) or '.', exist_ok=True)
    wb.save(output_path)
