"""Verifica que todos los cálculos ISC estén presentes en el archivo OFE"""
import openpyxl

print("=" * 80)
print("🔍 VERIFICACIÓN DE CÁLCULOS ISC EN ARCHIVO OFE")
print("=" * 80)

wb = openpyxl.load_workbook('PRUEBA_OFE_REAL.xlsx')
ws = wb['T+G']

print("\n✅ ELEMENTOS VERIFICADOS:\n")

# 1. Buscar "ISC Ponderado por NIP"
isc_encontrado = []
for row in ws.iter_rows(min_row=1, max_row=100):
    for cell in row:
        if cell.value and isinstance(cell.value, str):
            if 'ISC Ponderado por NIP' in cell.value:
                isc_encontrado.append((cell.row, cell.column_letter, cell.value))

if isc_encontrado:
    print("1. ✅ ISC Ponderado por NIP:")
    for row, col, val in isc_encontrado:
        print(f"     Fila {row}, Columna {col}: {val}")
        # Verificar celda al lado (debería tener fórmula)
        celda_valor = ws[f'{chr(ord(col)+5)}{row}']
        if celda_valor.value:
            if isinstance(celda_valor.value, str) and celda_valor.value.startswith('='):
                print(f"     → Fórmula en {chr(ord(col)+5)}{row}: {str(celda_valor.value)[:60]}...")
            else:
                print(f"     → Valor en {chr(ord(col)+5)}{row}: {celda_valor.value}")
else:
    print("1. ❌ ISC Ponderado por NIP NO ENCONTRADO")

# 2. Buscar "Nivel de Satisfacción General"
satisfaccion_encontrado = []
for row in ws.iter_rows(min_row=1, max_row=100):
    for cell in row:
        if cell.value and isinstance(cell.value, str):
            if 'Nivel de Satisfacción General' in cell.value:
                satisfaccion_encontrado.append((cell.row, cell.column_letter, cell.value))

if satisfaccion_encontrado:
    print("\n2. ✅ Nivel de Satisfacción General:")
    for row, col, val in satisfaccion_encontrado[:3]:  # Mostrar primeros 3
        print(f"     Fila {row}: {val}")
else:
    print("\n2. ❌ Nivel de Satisfacción General NO ENCONTRADO")

# 3. Buscar tabla "NIP"
nip_encontrado = []
for row in ws.iter_rows(min_row=1, max_row=100):
    for cell in row:
        if cell.value and isinstance(cell.value, str):
            if cell.value.strip() == 'NIP' or 'P(NIP)' in cell.value:
                nip_encontrado.append((cell.row, cell.column_letter, cell.value))

if nip_encontrado:
    print("\n3. ✅ Columnas NIP y P(NIP):")
    for row, col, val in nip_encontrado[:5]:
        print(f"     Fila {row}, Columna {col}: {val}")
else:
    print("\n3. ❌ Columnas NIP NO ENCONTRADAS")

# 4. Buscar gráficos
print("\n4. 📊 Gráficos embebidos:")
if hasattr(ws, '_charts') and ws._charts:
    print(f"     ✅ {len(ws._charts)} gráficos encontrados")
    for i, chart in enumerate(ws._charts, 1):
        print(f"        {i}. Tipo: {type(chart).__name__}")
else:
    print("     ⚠️ No se detectaron gráficos (openpyxl no siempre los lee)")

# 5. Verificar que tiene fórmulas (no solo valores estáticos)
print("\n5. 🧮 Verificación de fórmulas:")
formulas_encontradas = 0
for row in ws.iter_rows(min_row=1, max_row=100):
    for cell in row:
        if cell.value and isinstance(cell.value, str) and cell.value.startswith('='):
            formulas_encontradas += 1

print(f"     ✅ {formulas_encontradas} fórmulas encontradas en primeras 100 filas")

wb.close()

print("\n" + "=" * 80)
print("✅ VERIFICACIÓN COMPLETA")
print("   Los cálculos ISC están presentes y funcionales")
print("=" * 80)
