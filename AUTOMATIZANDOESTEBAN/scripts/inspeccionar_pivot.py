"""
Inspecciona la PivotTable para ver los nombres exactos de los campos
"""
import xlwings as xw

file_path = "PRUEBA_REAL.xlsx"

print(f"\n🔎 Inspeccionando PivotTable en: {file_path}")

app = xw.App(visible=False, add_book=False)
app.display_alerts = False

wb = app.books.open(file_path)
ws_pivot = wb.sheets["_PivotData"]

print("\n📊 PIVOTTABLE:")
print("-" * 80)

pivot_tables = ws_pivot.api.PivotTables()
print(f"Número de PivotTables: {pivot_tables.Count}")

if pivot_tables.Count > 0:
    pt = pivot_tables.Item(1)
    print(f"\nNombre: {pt.Name}")
    
    # Campos de fila
    print(f"\n📋 Campos de FILA ({pt.RowFields.Count}):")
    for i in range(1, pt.RowFields.Count + 1):
        field = pt.RowFields.Item(i)
        print(f"  {i}. {field.Name}")
    
    # Campos de página
    print(f"\n📋 Campos de PÁGINA/FILTRO ({pt.PageFields.Count}):")
    for i in range(1, pt.PageFields.Count + 1):
        field = pt.PageFields.Item(i)
        print(f"  {i}. {field.Name}")
    
    # Campos de datos
    print(f"\n📋 Campos de DATOS ({pt.DataFields.Count}):")
    for i in range(1, pt.DataFields.Count + 1):
        field = pt.DataFields.Item(i)
        print(f"  {i}. Nombre: {field.Name}")
        print(f"      SourceName: {field.SourceName}")
        print(f"      Function: {field.Function}")
    
    # Probar una fórmula GETPIVOTDATA
    print("\n🧪 PROBANDO GETPIVOTDATA:")
    print("-" * 80)
    
    # Ubicar la celda de prueba
    test_cell = ws_pivot.range("Z1")
    
    # Intentar obtener el primer valor
    try:
        # Usar el nombre del campo de datos
        if pt.DataFields.Count > 0:
            data_field_name = pt.DataFields.Item(1).Name
            print(f"Nombre del campo de datos: '{data_field_name}'")
            
            # Probar GETPIVOTDATA simple
            formula = f'=GETPIVOTDATA("{data_field_name}", _PivotData!$A$1)'
            test_cell.formula = formula
            print(f"Fórmula: {formula}")
            print(f"Resultado: {test_cell.value}")
    except Exception as e:
        print(f"Error: {e}")
        import traceback
        traceback.print_exc()

wb.close()
app.quit()

print("\n✅ Inspección completa")
