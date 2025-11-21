import openpyxl
import json

try:
    print("Cargando archivo...")
    wb = openpyxl.load_workbook(r'C:\Users\ecpereira\Desktop\AUTOMATIZANDOESTEBAN\Informe de Calidad OFE 202530.xlsx')
    print(f"Hojas disponibles: {wb.sheetnames}")
    
    ws = wb['T+G']
    print(f"Dimensiones: {ws.max_row} filas x {ws.max_column} columnas")
    
    # Extraer merged cells
    merged = [str(m) for m in ws.merged_cells.ranges]
    print(f"\nCeldas combinadas ({len(merged)}):")
    for m in merged[:20]:
        print(f"  {m}")
    
    # Extraer primeras 30 filas
    print("\n\nContenido (primeras 30 filas):")
    for row in range(1, 31):
        valores = []
        for col in range(1, min(30, ws.max_column + 1)):
            cell = ws.cell(row, col)
            if cell.value:
                col_letter = openpyxl.utils.get_column_letter(col)
                valores.append(f"{col_letter}: {str(cell.value)[:50]}")
        if valores:
            print(f"Fila {row}: {' | '.join(valores[:5])}")
    
    print("\n✅ Análisis completado")
    
except Exception as e:
    print(f"❌ Error: {e}")
    import traceback
    traceback.print_exc()
