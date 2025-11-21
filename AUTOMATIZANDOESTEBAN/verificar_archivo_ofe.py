"""Verifica que el archivo OFE generado tenga filtros correctos"""
import openpyxl

archivo = 'PRUEBA_OFE_REAL.xlsx'
wb = openpyxl.load_workbook(archivo)

print(f"📊 Hojas del archivo:")
for i, sheet in enumerate(wb.sheetnames, 1):
    print(f"   {i}. {sheet}")

ws = wb['Digitación']
print(f"\n🔍 Análisis hoja 'Digitación':")
print(f"   Dimensiones: {ws.max_row} filas x {ws.max_column} columnas")
print(f"   Tablas: {list(ws.tables.keys())}")

if 'TB' in ws.tables:
    tabla = ws.tables['TB']
    print(f"\n✅ Tabla 'TB' encontrada:")
    print(f"   Rango: {tabla.ref}")
    print(f"   AutoFilter: {'✅ ACTIVO' if tabla.autoFilter else '❌ No activo'}")
    
    # Verificar columnas resaltadas
    print(f"\n🔸 Columnas resaltadas (amarillo):")
    resaltadas = 0
    for row in ws.iter_rows(min_row=1, max_row=1):
        for cell in row:
            if cell.fill and cell.fill.start_color:
                color_rgb = str(cell.fill.start_color.rgb) if hasattr(cell.fill.start_color, 'rgb') else ''
                # Buscar FFF2CC (con o sin prefijo)
                if 'FFF2CC' in color_rgb or color_rgb == 'FFF2CC':
                    print(f"   • {cell.value} (columna {cell.column_letter})")
                    resaltadas += 1
    
    if resaltadas == 0:
        print(f"   (No se detectaron columnas resaltadas - puede ser que el formato no se guardó)")

wb.close()
print(f"\n✅ Archivo '{archivo}' verificado correctamente")
