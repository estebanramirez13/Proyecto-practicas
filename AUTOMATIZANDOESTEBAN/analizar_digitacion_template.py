"""
Analizar estructura de la hoja Digitación del template OFE
"""
import xlwings as xw
import pandas as pd

print("📊 Analizando hoja 'Digitación' del template OFE...")
print("="*80)

app = xw.App(visible=False)
try:
    wb = app.books.open(r'C:\Users\ecpereira\Desktop\AUTOMATIZANDOESTEBAN\Informe de Calidad OFE 202530.xlsx')
    ws = wb.sheets['Digitación']
    
    print("\n🔍 INFORMACIÓN GENERAL:")
    print(f"   Rango usado: {ws.used_range.address}")
    print(f"   Última fila con datos: {ws.used_range.last_cell.row}")
    print(f"   Última columna con datos: {ws.used_range.last_cell.column}")
    
    # Analizar encabezados
    print("\n📋 ENCABEZADOS (Fila 1):")
    ncols = ws.used_range.last_cell.column
    
    # Función para convertir número de columna a letra(s)
    def col_to_letter(n):
        result = ""
        while n > 0:
            n, remainder = divmod(n - 1, 26)
            result = chr(65 + remainder) + result
        return result
    
    last_col_letter = col_to_letter(ncols)
    headers = ws.range(f'A1:{last_col_letter}1').value
    if isinstance(headers, (list, tuple)):
        for i, h in enumerate(headers[:10], 1):  # Primeras 10 columnas
            print(f"   Col {i}: {h}")
        if len(headers) > 10:
            print(f"   ... y {len(headers)-10} columnas más")
    
    # Analizar formato de encabezados
    print("\n🎨 FORMATO DE ENCABEZADOS (Fila 1, Col A):")
    cell_a1 = ws.range('A1')
    print(f"   Font.Bold: {cell_a1.api.Font.Bold}")
    print(f"   Font.Size: {cell_a1.api.Font.Size}")
    print(f"   Font.Color: {cell_a1.api.Font.Color}")
    print(f"   Font.Name: {cell_a1.api.Font.Name}")
    print(f"   Interior.Color: {cell_a1.api.Interior.Color}")
    print(f"   Interior.ColorIndex: {cell_a1.api.Interior.ColorIndex}")
    print(f"   HorizontalAlignment: {cell_a1.api.HorizontalAlignment}")
    print(f"   VerticalAlignment: {cell_a1.api.VerticalAlignment}")
    print(f"   WrapText: {cell_a1.api.WrapText}")
    
    # Verificar si hay tabla
    print("\n📊 TABLAS DE EXCEL:")
    try:
        tables = ws.api.ListObjects
        print(f"   Número de tablas: {tables.Count}")
        if tables.Count > 0:
            for i in range(1, tables.Count + 1):
                table = tables.Item(i)
                print(f"\n   Tabla {i}:")
                print(f"      Nombre: {table.Name}")
                print(f"      Rango: {table.Range.Address}")
                print(f"      Estilo: {table.TableStyle}")
                print(f"      HeaderRowRange: {table.HeaderRowRange.Address if table.HeaderRowRange else 'N/A'}")
    except Exception as e:
        print(f"   No se pudieron leer tablas: {e}")
    
    # Analizar primeras filas de datos
    print("\n📝 PRIMERAS 3 FILAS DE DATOS:")
    for row in range(2, 5):
        valores = ws.range(f'A{row}:E{row}').value
        print(f"   Fila {row}: {valores}")
    
    # Analizar ancho de columnas
    print("\n📏 ANCHO DE COLUMNAS (primeras 10):")
    for col in range(1, min(11, ncols+1)):
        col_letter = chr(64 + col)
        width = ws.range(f'{col_letter}1').api.ColumnWidth
        print(f"   Col {col_letter}: {width:.2f}")
    
    # Buscar filtros o AutoFilter
    print("\n🔍 FILTROS:")
    try:
        if ws.api.AutoFilterMode:
            print(f"   AutoFilter activo: Sí")
            if ws.api.AutoFilter:
                print(f"   Rango de filtro: {ws.api.AutoFilter.Range.Address}")
        else:
            print(f"   AutoFilter activo: No")
    except Exception as e:
        print(f"   No se pudo verificar AutoFilter: {e}")
    
    wb.close()
    print("\n✅ Análisis completado")
    
except Exception as e:
    print(f"\n❌ Error: {e}")
    import traceback
    traceback.print_exc()
finally:
    app.quit()

print("="*80)
