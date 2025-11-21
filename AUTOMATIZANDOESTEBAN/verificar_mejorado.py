"""Verifica la estructura mejorada del archivo OFE"""
import openpyxl

wb = openpyxl.load_workbook('PRUEBA_OFE_REAL.xlsx')

print("=" * 70)
print("✅ VERIFICACIÓN DEL ARCHIVO MEJORADO")
print("=" * 70)

print("\n📚 HOJAS DEL ARCHIVO:")
for i, sheet in enumerate(wb.sheetnames, 1):
    marker = "⭐" if "Instrucciones" in sheet else "  "
    print(f"{marker} {i}. {sheet}")

ws_dig = wb['Digitación']
print("\n📊 HOJA 'Digitación':")
tabla_ref = ws_dig.tables['TB'].ref
ultima_fila_tabla = int(''.join(filter(str.isdigit, tabla_ref.split(':')[1])))
print(f"   Rango de tabla: {tabla_ref}")
print(f"   Última fila tabla: {ultima_fila_tabla}")
print(f"   Última fila archivo: {ws_dig.max_row}")

if ws_dig.max_row == ultima_fila_tabla:
    print(f"   ✅ Perfecto: NO hay contenido extra después de la tabla")
else:
    print(f"   ⚠️ Hay {ws_dig.max_row - ultima_fila_tabla} filas extras")

if "Instrucciones_Filtros" in wb.sheetnames:
    print("\n📄 HOJA 'Instrucciones_Filtros':")
    ws_inst = wb['Instrucciones_Filtros']
    print(f"   ✅ Hoja de instrucciones creada correctamente")
    print(f"   Contenido: {ws_inst.max_row} filas")
    
    print("\n   📝 Primeras 10 líneas:")
    for i in range(1, min(11, ws_inst.max_row + 1)):
        val = ws_inst[f'A{i}'].value
        if val:
            contenido = str(val)[:70]
            if len(str(val)) > 70:
                contenido += "..."
            print(f"      {i:2d}. {contenido}")

print("\n🎨 COLUMNAS RESALTADAS:")
for cell in ws_dig[1]:
    if cell.fill and cell.fill.start_color:
        color = str(cell.fill.start_color.rgb) if hasattr(cell.fill.start_color, 'rgb') else ''
        if 'FFF2CC' in color:
            print(f"   ✅ {cell.column_letter}: {cell.value}")

wb.close()

print("\n" + "=" * 70)
print("✅ VERIFICACIÓN COMPLETA")
print("=" * 70)
