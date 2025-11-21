"""
Análisis completo del informe de referencia OFE para replicar estructura exacta
"""
import openpyxl
import pandas as pd

print("=" * 90)
print("ANALISIS DEL INFORME OFE DE REFERENCIA")
print("=" * 90)

# Cargar informe de referencia
archivo_ref = 'Informe de Calidad OFE 202530.xlsx'
wb_ref = openpyxl.load_workbook(archivo_ref, data_only=False)

print(f"\nARCHIVO: {archivo_ref}")
print(f"   Hojas: {wb_ref.sheetnames}\n")

# Analizar cada hoja
for hoja in wb_ref.sheetnames:
    print(f"\n{'='*90}")
    print(f"HOJA: {hoja}")
    print('='*90)
    
    ws = wb_ref[hoja]
    print(f"   Dimensiones: {ws.max_row} filas x {ws.max_column} columnas")
    
    if hoja == 'T+G':
        print(f"\n   ESTRUCTURA DETALLADA (primeras 60 filas):\n")
        for i in range(1, 61):
            vals = []
            for col in ['A', 'B', 'C', 'D', 'E', 'F', 'G']:
                val = ws[f'{col}{i}'].value
                if val:
                    # Mostrar fórmulas si existen
                    if isinstance(val, str) and val.startswith('='):
                        val_str = val[:50] + "..." if len(val) > 50 else val
                        vals.append(f"{col}:FÓRMULA[{val_str}]")
                    else:
                        val_str = str(val)[:35]
                        if len(str(val)) > 35:
                            val_str += "..."
                        vals.append(f"{col}:{val_str}")
            if vals:
                print(f"      Fila {i:2d}: {' | '.join(vals)}")
    
    elif hoja == 'Digitación':
        print(f"\n   TABLA:")
        if ws.tables:
            for tabla_nombre, tabla in ws.tables.items():
                print(f"      Nombre: {tabla_nombre}")
                print(f"      Rango: {tabla.ref}")
                print(f"      AutoFilter: {'SÍ' if tabla.autoFilter else 'NO'}")
        
        print(f"\n   ENCABEZADOS (primeras 20 columnas):")
        for i in range(1, min(21, ws.max_column + 1)):
            val = ws.cell(1, i).value
            if val:
                print(f"      Col {i:2d}: {str(val)[:60]}")
    
    elif hoja == 'Metodología':
        print(f"\n   CONTENIDO:")
        for i in range(1, min(30, ws.max_row + 1)):
            val_a = ws[f'A{i}'].value
            if val_a:
                print(f"      Fila {i}: {str(val_a)[:70]}")

wb_ref.close()

print("\n" + "=" * 90)
print("ANALISIS COMPLETO")
print("=" * 90)
