"""
Analizar estructura del archivo de referencia OFE
Para entender cómo están los filtros/slicers
"""
import xlwings as xw

archivo = r"C:\Users\ecpereira\Desktop\AUTOMATIZANDOESTEBAN\Informe de Calidad OFE 202530.xlsx"

app = xw.App(visible=False)
try:
    wb = app.books.open(archivo)
    ws = wb.sheets['T+G']
    
    print("="*60)
    print("ANÁLISIS DEL ARCHIVO DE REFERENCIA OFE")
    print("="*60)
    
    # Ver primeras 30 filas
    print("\n📋 PRIMERAS 30 FILAS:")
    print("-"*60)
    for i in range(1, 31):
        fila_values = ws.range(f'A{i}:G{i}').value
        if any(v for v in fila_values if v):
            print(f"Fila {i:2d}: {fila_values}")
    
    # Buscar slicers/segmentadores
    print("\n🎛️ SLICERS/SEGMENTADORES:")
    print("-"*60)
    try:
        slicers = ws.api.Slicers
        print(f"Total de slicers: {slicers.Count}")
        for i in range(1, slicers.Count + 1):
            slicer = slicers.Item(i)
            print(f"  - Slicer {i}: {slicer.Name}")
            print(f"    Fuente: {slicer.SlicerCache.SourceName}")
            print(f"    Posición: Fila {slicer.Top}, Col {slicer.Left}")
    except Exception as e:
        print(f"No se pudieron leer slicers: {e}")
    
    # Buscar tablas
    print("\n📊 TABLAS:")
    print("-"*60)
    try:
        tables = ws.api.ListObjects
        print(f"Total de tablas: {tables.Count}")
        for i in range(1, tables.Count + 1):
            table = tables.Item(i)
            print(f"  - Tabla {i}: {table.Name}")
            print(f"    Rango: {table.Range.Address}")
    except Exception as e:
        print(f"No se pudieron leer tablas: {e}")
    
    # Buscar filtros automáticos
    print("\n🔍 FILTROS AUTOMÁTICOS:")
    print("-"*60)
    try:
        if ws.api.AutoFilterMode:
            print("✅ La hoja tiene AutoFilter activado")
            autofilter = ws.api.AutoFilter
            print(f"   Rango: {autofilter.Range.Address}")
        else:
            print("❌ No hay AutoFilter en la hoja")
    except Exception as e:
        print(f"Error: {e}")
    
    # Ver celdas combinadas
    print("\n🔗 CELDAS COMBINADAS (primeras 10):")
    print("-"*60)
    count = 0
    for row in range(1, 50):
        for col in range(1, 20):
            try:
                cell = ws.range((row, col))
                merge_area = cell.api.MergeArea
                if merge_area.Count > 1:
                    first_row = merge_area.Row
                    first_col = merge_area.Column
                    if row == first_row and col == first_col:
                        addr = merge_area.Address.replace('$', '')
                        val = cell.value
                        print(f"  {addr}: '{val}'")
                        count += 1
                        if count >= 10:
                            break
            except:
                pass
        if count >= 10:
            break
    
    wb.close()
    print("\n" + "="*60)
    
finally:
    app.quit()
