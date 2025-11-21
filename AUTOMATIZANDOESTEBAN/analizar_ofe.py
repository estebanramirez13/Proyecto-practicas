import openpyxl

archivo = r'C:\Users\ecpereira\Desktop\AUTOMATIZANDOESTEBAN\Informe de Calidad OFE 202530.xlsx'

print("Analizando:", archivo)
print()

wb = openpyxl.load_workbook(archivo, data_only=False)

print("HOJAS:", wb.sheetnames)
print()

for nombre_hoja in wb.sheetnames[:3]:  # Primeras 3 hojas
    ws = wb[nombre_hoja]
    print(f"=== {nombre_hoja} ===")
    print(f"Dimensiones: {ws.dimensions}")
    
    # Primeras 10 filas
    for i, row in enumerate(ws.iter_rows(min_row=1, max_row=10, values_only=True), 1):
        if any(row):
            print(f"Fila {i}: {row[:8]}")  # Primeras 8 columnas
    print()

wb.close()
