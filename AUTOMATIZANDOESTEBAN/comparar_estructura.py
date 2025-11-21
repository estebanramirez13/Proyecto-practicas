"""Compara estructura T+G entre OFE y otro informe de oficina"""
import openpyxl
import os

print("=" * 80)
print("🔍 COMPARACIÓN DE ESTRUCTURA T+G")
print("=" * 80)

# 1. Revisar archivo OFE
print("\n1️⃣ ARCHIVO OFE (PRUEBA_OFE_REAL.xlsx):\n")
wb_ofe = openpyxl.load_workbook('PRUEBA_OFE_REAL.xlsx')
ws_ofe = wb_ofe['T+G']

print("   Primeras 35 filas de la columna A (Ficha Técnica):")
for i in range(1, 36):
    val_a = ws_ofe[f'A{i}'].value
    val_b = ws_ofe[f'B{i}'].value
    if val_a or val_b:
        a_str = str(val_a)[:35] if val_a else ""
        b_str = str(val_b)[:35] if val_b else ""
        print(f"      {i:2d}. A: {a_str:<35} | B: {b_str}")

print("\n   Búsqueda de cálculos ISC:")
isc_encontrado = False
for row in range(1, ws_ofe.max_row + 1):
    for col in ['A', 'B', 'C', 'D', 'E', 'F']:
        val = ws_ofe[f'{col}{row}'].value
        if val and isinstance(val, str) and 'ISC' in val.upper():
            print(f"      ✅ Fila {row}, Col {col}: {val[:60]}")
            isc_encontrado = True
            if row <= 50:  # Mostrar contexto
                for i in range(max(1, row-2), min(ws_ofe.max_row, row+3)):
                    a_val = ws_ofe[f'A{i}'].value
                    b_val = ws_ofe[f'B{i}'].value
                    if a_val or b_val:
                        print(f"         {i:2d}. {str(a_val)[:30] if a_val else '':<30} | {str(b_val)[:20] if b_val else ''}")
                break
        if isc_encontrado:
            break
    if isc_encontrado:
        break

if not isc_encontrado:
    print("      ⚠️ No se encontraron cálculos ISC")

wb_ofe.close()

# 2. Buscar otro informe de oficina para comparar
print("\n2️⃣ BUSCANDO ARCHIVO DE REFERENCIA DE OTRA OFICINA:")
archivos_ref = [f for f in os.listdir('.') if f.endswith('.xlsx') and 'OFE' not in f and 'PRUEBA' not in f]
if archivos_ref:
    archivo_ref = archivos_ref[0]
    print(f"   Usando: {archivo_ref}")
    
    try:
        wb_ref = openpyxl.load_workbook(archivo_ref)
        if 'T+G' in wb_ref.sheetnames:
            ws_ref = wb_ref['T+G']
            print(f"\n   Primeras 35 filas de T+G:")
            for i in range(1, 36):
                val_a = ws_ref[f'A{i}'].value
                val_b = ws_ref[f'B{i}'].value
                if val_a or val_b:
                    a_str = str(val_a)[:35] if val_a else ""
                    b_str = str(val_b)[:35] if val_b else ""
                    print(f"      {i:2d}. A: {a_str:<35} | B: {b_str}")
        wb_ref.close()
    except Exception as e:
        print(f"   ⚠️ Error abriendo archivo: {e}")
else:
    print("   ⚠️ No se encontraron archivos de referencia")

print("\n" + "=" * 80)
print("✅ COMPARACIÓN COMPLETADA")
print("=" * 80)
