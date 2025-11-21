import pandas as pd
import openpyxl

print("Leyendo archivo de referencia...")
file_path = r'C:\Users\ecpereira\Desktop\AUTOMATIZANDOESTEBAN\Informe de Calidad OFE 202530.xlsx'

# Leer con pandas para ver los datos
df = pd.read_excel(file_path, sheet_name='T+G', header=None, nrows=50)
print("\n=== CONTENIDO T+G (primeras 50 filas) ===")
print(df.to_string())

# Ahora leer fórmulas con openpyxl
print("\n\n=== FÓRMULAS EN T+G ===")
wb = openpyxl.load_workbook(file_path)
ws = wb['T+G']

for row in range(1, 51):
    for col in range(1, 36):
        cell = ws.cell(row, col)
        if isinstance(cell.value, str) and cell.value.startswith('='):
            col_letter = openpyxl.utils.get_column_letter(col)
            print(f"{col_letter}{row}: {cell.value}")

print("\n\n=== CELDAS COMBINADAS ===")
for merged in ws.merged_cells.ranges:
    print(merged)
