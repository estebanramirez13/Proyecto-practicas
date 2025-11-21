"""Comparación detallada entre archivo OFE y archivo de referencia"""
import openpyxl
from openpyxl.utils import get_column_letter

print("=" * 90)
print("🔍 COMPARACIÓN DETALLADA: OFE vs REFERENCIA")
print("=" * 90)

# Cargar ambos archivos
print("\n📂 Cargando archivos...")
wb_ofe = openpyxl.load_workbook('PRUEBA_OFE_REAL.xlsx')
wb_ref = openpyxl.load_workbook('ENCUESTAS AGOSTO.xlsx')

print("✅ OFE:", wb_ofe.sheetnames)
print("✅ REF:", wb_ref.sheetnames)

# Comparar estructura de hojas
print("\n" + "=" * 90)
print("1️⃣ COMPARACIÓN DE HOJAS")
print("=" * 90)

hojas_comunes = ['Digitación', 'T+G', 'Metodología']
for hoja in hojas_comunes:
    if hoja in wb_ofe.sheetnames and hoja in wb_ref.sheetnames:
        print(f"\n✅ Hoja: {hoja}")
        ws_ofe = wb_ofe[hoja]
        ws_ref = wb_ref[hoja]
        print(f"   OFE: {ws_ofe.max_row} filas x {ws_ofe.max_column} cols")
        print(f"   REF: {ws_ref.max_row} filas x {ws_ref.max_column} cols")
    else:
        presente_ofe = "✅" if hoja in wb_ofe.sheetnames else "❌"
        presente_ref = "✅" if hoja in wb_ref.sheetnames else "❌"
        print(f"\n⚠️ Hoja: {hoja} - OFE:{presente_ofe} REF:{presente_ref}")

# Comparar FICHA TÉCNICA en T+G
print("\n" + "=" * 90)
print("2️⃣ COMPARACIÓN DETALLADA HOJA T+G (Primeras 40 filas)")
print("=" * 90)

ws_ofe_tg = wb_ofe['T+G']
ws_ref_tg = wb_ref['T+G']

print("\n📊 ARCHIVO OFE:")
print("   " + "-" * 80)
for i in range(1, 41):
    vals = []
    for col in ['A', 'B', 'C', 'D', 'E']:
        val = ws_ofe_tg[f'{col}{i}'].value
        if val:
            val_str = str(val)[:20]
            if len(str(val)) > 20:
                val_str += "..."
            vals.append(f"{col}:{val_str}")
    if vals:
        print(f"   Fila {i:2d}: {' | '.join(vals)}")

print("\n📊 ARCHIVO REFERENCIA:")
print("   " + "-" * 80)
for i in range(1, 41):
    vals = []
    for col in ['A', 'B', 'C', 'D', 'E']:
        val = ws_ref_tg[f'{col}{i}'].value
        if val:
            val_str = str(val)[:20]
            if len(str(val)) > 20:
                val_str += "..."
            vals.append(f"{col}:{val_str}")
    if vals:
        print(f"   Fila {i:2d}: {' | '.join(vals)}")

# Comparar TABLA en Digitación
print("\n" + "=" * 90)
print("3️⃣ COMPARACIÓN TABLA EN DIGITACIÓN")
print("=" * 90)

ws_ofe_dig = wb_ofe['Digitación']
ws_ref_dig = wb_ref['Digitación']

print("\n📋 TABLAS:")
print(f"   OFE: {list(ws_ofe_dig.tables.keys())}")
print(f"   REF: {list(ws_ref_dig.tables.keys())}")

if 'TB' in ws_ofe_dig.tables and 'TB' in ws_ref_dig.tables:
    tabla_ofe = ws_ofe_dig.tables['TB']
    tabla_ref = ws_ref_dig.tables['TB']
    print(f"\n   Tabla OFE: {tabla_ofe.ref}")
    print(f"   Tabla REF: {tabla_ref.ref}")
    print(f"\n   AutoFilter OFE: {'✅' if tabla_ofe.autoFilter else '❌'}")
    print(f"   AutoFilter REF: {'✅' if tabla_ref.autoFilter else '❌'}")

# Verificar celdas combinadas en T+G
print("\n" + "=" * 90)
print("4️⃣ CELDAS COMBINADAS EN T+G (primeras 50)")
print("=" * 90)

print("\n📋 OFE:")
merged_ofe = list(ws_ofe_tg.merged_cells)[:50]
print(f"   Total: {len(ws_ofe_tg.merged_cells)} celdas combinadas")
for i, merge in enumerate(merged_ofe[:10], 1):
    print(f"   {i}. {merge}")

print("\n📋 REF:")
merged_ref = list(ws_ref_tg.merged_cells)[:50]
print(f"   Total: {len(ws_ref_tg.merged_cells)} celdas combinadas")
for i, merge in enumerate(merged_ref[:10], 1):
    print(f"   {i}. {merge}")

wb_ofe.close()
wb_ref.close()

print("\n" + "=" * 90)
print("✅ COMPARACIÓN COMPLETADA")
print("=" * 90)
