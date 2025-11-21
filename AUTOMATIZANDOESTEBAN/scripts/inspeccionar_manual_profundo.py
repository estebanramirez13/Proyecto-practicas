"""
Inspección PROFUNDA del archivo manual para entender su arquitectura
"""
import xlwings as xw

manual_file = r"C:\Users\ecpereira\OneDrive - Universidad del Norte\General - EQUIPO IM PLANEACIÓN\PRACTICANTE\2025\2025-30\AUTOMATIZANDOESTEBAN (1)\AUTOMATIZANDOESTEBAN\Informe de Calidad OFE 202530.xlsx"

print(f"\n🔬 INSPECCIÓN PROFUNDA DEL ARCHIVO MANUAL")
print("=" * 80)

app = xw.App(visible=False, add_book=False)
app.display_alerts = False

try:
    wb = app.books.open(manual_file)
    
    # Listar todas las hojas
    print(f"\n📑 HOJAS EN EL ARCHIVO:")
    print("-" * 80)
    for i, sheet in enumerate(wb.sheets, 1):
        visible_status = "Visible" if sheet.api.Visible == -1 else "Oculta"
        print(f"{i}. {sheet.name:30} ({visible_status})")
    
    # Inspeccionar hoja T+G
    print(f"\n📊 HOJA T+G - FÓRMULAS (primeras 20):")
    print("-" * 80)
    ws_tg = wb.sheets["T+G"]
    
    formulas_found = 0
    for row in ws_tg.used_range.rows:
        for cell in row:
            if cell.formula and cell.formula.startswith('=') and "COUNTIF" not in cell.formula.upper():
                print(f"{cell.address}: {cell.formula[:120]}")
                formulas_found += 1
                if formulas_found >= 20:
                    break
        if formulas_found >= 20:
            break
    
    # Buscar fórmulas con COUNTIF
    print(f"\n🔍 FÓRMULAS CON COUNTIF EN T+G:")
    print("-" * 80)
    countif_found = 0
    for row in ws_tg.used_range.rows:
        for cell in row:
            if cell.formula and "COUNTIF" in cell.formula.upper():
                print(f"{cell.address}: {cell.formula[:120]}")
                countif_found += 1
                if countif_found >= 5:
                    break
        if countif_found >= 5:
            break
    
    if countif_found == 0:
        print("⚠️  NO se encontraron fórmulas COUNTIF en T+G")
        print("   → El archivo manual usa otra estrategia (probablemente valores estáticos o PivotTables)")
    
    # Buscar hojas ocultas con PivotTables
    print(f"\n📊 PIVOTTABLES EN EL ARCHIVO:")
    print("-" * 80)
    for sheet in wb.sheets:
        try:
            pivots = sheet.api.PivotTables()
            if pivots.Count > 0:
                print(f"\n{sheet.name} ({pivots.Count} PivotTables):")
                for i in range(1, min(pivots.Count + 1, 3)):  # Mostrar max 2
                    pt = pivots.Item(i)
                    print(f"  - {pt.Name}")
                    print(f"    Datos: {pt.DataFields.Count} campos")
                    print(f"    Filas: {pt.RowFields.Count} campos")
                    print(f"    Páginas: {pt.PageFields.Count} campos")
        except:
            pass
    
    wb.close()
    print(f"\n✅ Inspección completa")
    
except Exception as e:
    print(f"\n❌ Error: {e}")
    import traceback
    traceback.print_exc()

app.quit()
