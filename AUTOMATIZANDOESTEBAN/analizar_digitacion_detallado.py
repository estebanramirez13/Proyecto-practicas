"""
Análisis detallado de filas 1-3 de Digitación del template
"""
import xlwings as xw

print("📊 Análisis detallado de estructura de Digitación...")
print("="*80)

app = xw.App(visible=False)
try:
    wb = app.books.open(r'C:\Users\ecpereira\Desktop\AUTOMATIZANDOESTEBAN\Informe de Calidad OFE 202530.xlsx')
    ws = wb.sheets['Digitación']
    
    # Convertir número de columna a letra
    def col_to_letter(n):
        result = ""
        while n > 0:
            n, remainder = divmod(n - 1, 26)
            result = chr(65 + remainder) + result
        return result
    
    ncols = ws.used_range.last_cell.column
    
    print("\n📋 FILA 1 (Encabezados de sección):")
    last_col = col_to_letter(min(30, ncols))
    fila1 = ws.range(f'A1:{last_col}1').value
    if fila1:
        if not isinstance(fila1, (list, tuple)):
            fila1 = [fila1]
        for i, val in enumerate(fila1, 1):
            if val:
                print(f"   Col {col_to_letter(i)}: '{val}'")
    
    print("\n📋 FILA 2 (Encabezados de columna - parte de tabla BDT):")
    fila2 = ws.range(f'A2:{last_col}2').value
    if fila2:
        if not isinstance(fila2, (list, tuple)):
            fila2 = [fila2]
        for i, val in enumerate(fila2, 1):
            print(f"   Col {col_to_letter(i)}: '{val}'")
    
    print("\n📋 FILA 3 (Primera fila de datos):")
    fila3 = ws.range(f'A3:J3').value
    if fila3:
        if not isinstance(fila3, (list, tuple)):
            fila3 = [fila3]
        for i, val in enumerate(fila3, 1):
            print(f"   Col {col_to_letter(i)}: {val}")
    
    # Verificar celdas combinadas en fila 1
    print("\n🔗 CELDAS COMBINADAS (Fila 1):")
    for col in range(1, min(30, ncols+1)):
        cell = ws.range(f'{col_to_letter(col)}1')
        try:
            if cell.api.MergeCells:
                merge_area = cell.api.MergeArea.Address
                print(f"   {col_to_letter(col)}1: Combinada en {merge_area}")
        except:
            pass
    
    # Formato de fila 2 (encabezados de tabla)
    print("\n🎨 FORMATO FILA 2 (Encabezados de tabla BDT):")
    cell_a2 = ws.range('A2')
    print(f"   Font.Bold: {cell_a2.api.Font.Bold}")
    print(f"   Font.Size: {cell_a2.api.Font.Size}")
    print(f"   Font.Color: {cell_a2.api.Font.Color}")
    print(f"   Interior.Color: {cell_a2.api.Interior.Color}")
    print(f"   Interior.ColorIndex: {cell_a2.api.Interior.ColorIndex}")
    print(f"   HorizontalAlignment: {cell_a2.api.HorizontalAlignment}")
    print(f"   WrapText: {cell_a2.api.WrapText}")
    
    # Información de la tabla BDT
    print("\n📊 TABLA BDT:")
    table = ws.api.ListObjects.Item(1)
    print(f"   Nombre: {table.Name}")
    print(f"   Rango completo: {table.Range.Address}")
    print(f"   HeaderRowRange: {table.HeaderRowRange.Address}")
    print(f"   DataBodyRange: {table.DataBodyRange.Address}")
    print(f"   Estilo: {table.TableStyle}")
    print(f"   ShowTableStyleFirstColumn: {table.ShowTableStyleFirstColumn}")
    print(f"   ShowTableStyleLastColumn: {table.ShowTableStyleLastColumn}")
    print(f"   ShowTableStyleRowStripes: {table.ShowTableStyleRowStripes}")
    
    wb.close()
    print("\n✅ Análisis completado")
    
except Exception as e:
    print(f"\n❌ Error: {e}")
    import traceback
    traceback.print_exc()
finally:
    app.quit()

print("="*80)
