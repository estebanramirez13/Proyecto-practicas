"""
Verifica que las fórmulas se convirtieron correctamente a GETPIVOTDATA
"""
import xlwings as xw

file_path = "PRUEBA_REAL.xlsx"

print(f"\n🔎 Verificando conversión a GETPIVOTDATA en: {file_path}")

app = xw.App(visible=False, add_book=False)
app.display_alerts = False

wb = app.books.open(file_path)
ws_tg = wb.sheets["T+G"]

# Obtener algunas fórmulas de muestra
print("\n📋 FÓRMULAS EN T+G (primeras 10 con fórmulas):")
print("-" * 80)

count = 0
for row in ws_tg.used_range.rows:
    for cell in row:
        if cell.formula and cell.formula.startswith('='):
            print(f"Celda {cell.address}: {cell.formula[:100]}")
            count += 1
            if count >= 10:
                break
    if count >= 10:
        break

# Verificar hoja _PivotData
print(f"\n📊 HOJA _PivotData:")
print("-" * 80)
try:
    ws_pivot = wb.sheets["_PivotData"]
    print(f"✓ Hoja existe")
    print(f"  Visible: {ws_pivot.api.Visible}")
    
    # Verificar PivotTable
    try:
        pivot_tables = ws_pivot.api.PivotTables()
        print(f"  PivotTables: {pivot_tables.Count}")
        if pivot_tables.Count > 0:
            pt = pivot_tables(1)
            print(f"  Nombre: {pt.Name}")
            print(f"  Campos de fila: {pt.RowFields().Count}")
            print(f"  Campos de página (filtros): {pt.PageFields().Count}")
            print(f"  Campos de datos: {pt.DataFields().Count}")
    except Exception as e:
        print(f"  Error: {e}")
except Exception as e:
    print(f"✗ No se encontró: {e}")

# Verificar slicers
print(f"\n🎛️ SLICERS EN T+G:")
print("-" * 80)
try:
    slicers = ws_tg.api.Slicers
    print(f"Total: {slicers.Count}")
    for i in range(1, slicers.Count + 1):
        slc = slicers(i)
        print(f"  {i}. {slc.Name}")
        print(f"     Caption: {slc.Caption}")
        cache = slc.SlicerCache
        print(f"     SourceType: {cache.SourceType}")
        print(f"     SourceName: {cache.SourceName}")
        try:
            print(f"     PivotTables conectadas: {cache.PivotTables.Count}")
        except:
            pass
except Exception as e:
    print(f"Error: {e}")

wb.close()
app.quit()

print("\n✅ Verificación completa")
