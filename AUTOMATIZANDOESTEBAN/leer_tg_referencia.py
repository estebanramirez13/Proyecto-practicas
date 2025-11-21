import openpyxl
import pandas as pd

# Cargar el archivo de referencia
wb = openpyxl.load_workbook(r'C:\Users\ecpereira\Desktop\AUTOMATIZANDOESTEBAN\Informe de Calidad OFE 202530.xlsx', data_only=True)
ws = wb['T+G']

print("=== ESTRUCTURA T+G (Primeras 40 filas) ===\n")

# Leer las primeras 40 filas y 35 columnas
for row_idx in range(1, 41):
    row_data = []
    for col_idx in range(1, 36):
        cell = ws.cell(row_idx, col_idx)
        if cell.value is not None:
            col_letter = openpyxl.utils.get_column_letter(col_idx)
            row_data.append(f"{col_letter}{row_idx}: {cell.value}")
    
    if row_data:
        print(f"Fila {row_idx}: {' | '.join(row_data[:10])}")  # Primeros 10 valores
        if len(row_data) > 10:
            print(f"          ... {len(row_data)-10} valores más")

print("\n=== MERGED CELLS (Celdas combinadas) ===")
for merged_range in ws.merged_cells.ranges:
    print(f"  {merged_range}")

print("\n=== FORMULAS en primeras 40 filas ===")
wb_formulas = openpyxl.load_workbook(r'C:\Users\ecpereira\Desktop\AUTOMATIZANDOESTEBAN\Informe de Calidad OFE 202530.xlsx')
ws_formulas = wb_formulas['T+G']

for row_idx in range(1, 41):
    for col_idx in range(1, 36):
        cell = ws_formulas.cell(row_idx, col_idx)
        if cell.data_type == 'f':  # Es una fórmula
            col_letter = openpyxl.utils.get_column_letter(col_idx)
            print(f"  {col_letter}{row_idx}: {cell.value}")
