"""
Comparar estructura de Digitación entre template y archivo generado
"""
import xlwings as xw

print("📊 Comparando hoja 'Digitación'...")
print("="*80)

def col_to_letter(n):
    result = ""
    while n > 0:
        n, remainder = divmod(n - 1, 26)
        result = chr(65 + remainder) + result
    return result

app = xw.App(visible=False)
try:
    # Abrir ambos archivos
    template = app.books.open(r'C:\Users\ecpereira\Desktop\AUTOMATIZANDOESTEBAN\Informe de Calidad OFE 202530.xlsx')
    generado = app.books.open(r'C:\Users\ecpereira\Desktop\AUTOMATIZANDOESTEBAN\PRUEBA_OFE_REAL.xlsx')
    
    ws_template = template.sheets['Digitación']
    ws_generado = generado.sheets['Digitación']
    
    print("\n🔍 TEMPLATE:")
    print(f"   Rango usado: {ws_template.used_range.address}")
    print(f"   Última fila: {ws_template.used_range.last_cell.row}")
    
    print("\n🔍 GENERADO:")
    print(f"   Rango usado: {ws_generado.used_range.address}")
    print(f"   Última fila: {ws_generado.used_range.last_cell.row}")
    
    # Comparar fila 1
    print("\n📋 FILA 1 (Encabezados de sección):")
    print("   Template:")
    fila1_t = ws_template.range('A1:J1').value
    if fila1_t:
        if not isinstance(fila1_t, (list, tuple)):
            fila1_t = [fila1_t]
        for i, val in enumerate(fila1_t, 1):
            if val:
                print(f"      Col {col_to_letter(i)}: '{val}'")
    
    print("   Generado:")
    fila1_g = ws_generado.range('A1:J1').value
    if fila1_g:
        if not isinstance(fila1_g, (list, tuple)):
            fila1_g = [fila1_g]
        for i, val in enumerate(fila1_g, 1):
            if val:
                print(f"      Col {col_to_letter(i)}: '{val}'")
    
    # Comparar formato de fila 2 (encabezados)
    print("\n🎨 FILA 2 (Encabezados de tabla):")
    print("   Template A2:")
    cell_t = ws_template.range('A2')
    print(f"      Bold: {cell_t.api.Font.Bold}, Color fondo: {cell_t.api.Interior.Color}")
    
    print("   Generado A2:")
    cell_g = ws_generado.range('A2')
    print(f"      Bold: {cell_g.api.Font.Bold}, Color fondo: {cell_g.api.Interior.Color}")
    
    # Comparar tablas
    print("\n📊 TABLAS:")
    print("   Template:")
    try:
        tables_t = ws_template.api.ListObjects
        if tables_t.Count > 0:
            table_t = tables_t.Item(1)
            print(f"      Nombre: {table_t.Name}, Rango: {table_t.Range.Address}")
    except Exception as e:
        print(f"      Error: {e}")
    
    print("   Generado:")
    try:
        tables_g = ws_generado.api.ListObjects
        if tables_g.Count > 0:
            table_g = tables_g.Item(1)
            print(f"      Nombre: {table_g.Name}, Rango: {table_g.Range.Address}")
    except Exception as e:
        print(f"      Error: {e}")
    
    # Comparar primeras 3 filas de datos
    print("\n📝 PRIMERAS 3 FILAS DE DATOS:")
    print("   Template (fila 3):")
    print(f"      {ws_template.range('A3:E3').value}")
    print("   Generado (fila 3):")
    print(f"      {ws_generado.range('A3:E3').value}")
    
    template.close()
    generado.close()
    print("\n✅ Comparación completada")
    
except Exception as e:
    print(f"\n❌ Error: {e}")
    import traceback
    traceback.print_exc()
finally:
    app.quit()

print("="*80)
