"""Revisa problemas en el archivo OFE generado"""
import openpyxl

archivo = 'PRUEBA_OFE_REAL.xlsx'
wb = openpyxl.load_workbook(archivo)
ws = wb['Digitación']

print("=" * 70)
print("📊 REVISIÓN COMPLETA DEL ARCHIVO OFE")
print("=" * 70)

# 1. Dimensiones
print(f"\n1️⃣ DIMENSIONES:")
print(f"   Rango total: A1:{openpyxl.utils.get_column_letter(ws.max_column)}{ws.max_row}")
print(f"   Filas: {ws.max_row}, Columnas: {ws.max_column}")

# 2. Tabla
print(f"\n2️⃣ TABLA:")
if 'TB' in ws.tables:
    tabla = ws.tables['TB']
    print(f"   Nombre: {tabla.name}")
    print(f"   Rango: {tabla.ref}")
    print(f"   AutoFilter: {'✅ SÍ' if tabla.autoFilter else '❌ NO'}")
else:
    print("   ❌ No se encontró tabla TB")

# 3. Últimas filas (donde deberían estar las notas)
print(f"\n3️⃣ ÚLTIMAS 15 FILAS DEL ARCHIVO:")
inicio = max(1, ws.max_row - 14)
for i in range(inicio, ws.max_row + 1):
    val_a = ws[f'A{i}'].value
    if val_a:
        # Mostrar contenido
        contenido = str(val_a)[:80]
        if len(str(val_a)) > 80:
            contenido += "..."
        print(f"   Fila {i:3d}: {contenido}")
    else:
        print(f"   Fila {i:3d}: (vacía)")

# 4. Buscar celdas con "FILTROS" o notas
print(f"\n4️⃣ BUSCANDO NOTAS DE USO:")
notas_encontradas = False
for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=5):
    for cell in row:
        if cell.value and isinstance(cell.value, str):
            if 'FILTRO' in cell.value.upper() or 'USO DE' in cell.value.upper():
                print(f"   ✅ Fila {cell.row}, Columna {cell.column_letter}: {cell.value[:60]}...")
                notas_encontradas = True

if not notas_encontradas:
    print("   ⚠️ No se encontraron notas de uso")

# 5. Columnas resaltadas
print(f"\n5️⃣ COLUMNAS RESALTADAS (amarillo):")
resaltadas = []
for cell in ws[1]:
    if cell.fill and cell.fill.start_color:
        color = str(cell.fill.start_color.rgb) if hasattr(cell.fill.start_color, 'rgb') else ''
        if 'FFF2CC' in color:
            resaltadas.append(f"{cell.column_letter}: {cell.value}")

if resaltadas:
    for col in resaltadas:
        print(f"   ✅ {col}")
else:
    print("   ⚠️ No se detectaron columnas resaltadas")

# 6. Verificar si hay filas después de la tabla
print(f"\n6️⃣ ANÁLISIS DE ESTRUCTURA:")
if 'TB' in ws.tables:
    tabla_rango = ws.tables['TB'].ref
    # Extraer última fila de la tabla
    ultima_fila_tabla = int(tabla_rango.split(':')[1][1:])
    filas_extra = ws.max_row - ultima_fila_tabla
    
    print(f"   Tabla termina en fila: {ultima_fila_tabla}")
    print(f"   Archivo termina en fila: {ws.max_row}")
    print(f"   Filas después de tabla: {filas_extra}")
    
    if filas_extra > 0:
        print(f"\n   📝 Contenido después de la tabla:")
        for i in range(ultima_fila_tabla + 1, min(ultima_fila_tabla + 10, ws.max_row + 1)):
            vals = []
            for col in ['A', 'B', 'C', 'D', 'E']:
                val = ws[f'{col}{i}'].value
                if val:
                    vals.append(f"{col}:{str(val)[:30]}")
            if vals:
                print(f"      Fila {i}: {' | '.join(vals)}")

wb.close()

print("\n" + "=" * 70)
print("✅ Revisión completa")
print("=" * 70)
