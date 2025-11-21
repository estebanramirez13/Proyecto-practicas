"""
Test simple: generar informe con slicers usando el flujo de la app
"""
import pandas as pd
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
os.chdir(HERE)

# Cargar datos
print("1. Cargando Tba.xlsx...")
df = pd.read_excel('Tba.xlsx')
print(f"   ✓ {len(df)} filas, {len(df.columns)} columnas")

# Configurar
preguntas = ['1', '2', '3']
general = 'General'
slicers = ['El auxiliar del almacén que lo atendió fue', 'Servicio Recibido']

print(f"\n2. Configuración:")
print(f"   Preguntas: {preguntas}")
print(f"   General: {general}")
print(f"   Slicers: {slicers}")

# Sanitizar nombres (simple)
import re
def sanitize(name):
    name = str(name).strip()
    name = re.sub(r'[^\w\s]', '', name)
    name = re.sub(r'\s+', '_', name)
    return name

mapping = {col: sanitize(col) for col in df.columns}
df_clean = df.rename(columns=mapping)

preguntas_clean = [mapping[p] for p in preguntas]
general_clean = mapping[general]
slicers_clean = [mapping[s] for s in slicers]

print(f"\n3. Nombres sanitizados:")
print(f"   Slicers: {slicers_clean}")

# Guardar temporal
temp = 'temp_tba.xlsx'
df_clean.to_excel(temp, index=False)

# Generar con el script de Almacen
print(f"\n4. Generando informe...")
output = 'TEST_SLICERS_SIMPLE.xlsx'

from tools.generator_contract import ExportParams
import importlib.util

spec = importlib.util.spec_from_file_location(
    "gen", 
    os.path.join(HERE, 'Script de los formatos', 'Generararchivoexcel_Almacen.py')
)
gen = importlib.util.module_from_spec(spec)
spec.loader.exec_module(gen)

params = ExportParams(
    data=df_clean,
    output_path=output,
    meta={
        'Preguntas': preguntas_clean,
        'general': general_clean,
        'oficina': 'TEST ALMACEN',
        'proceso': 'Test Slicers',
        'columnas_observaciones': []
    }
)

gen.excel_exportar(params)
print(f"   ✓ Generado: {output}")

# Verificar tabla en el archivo
print(f"\n5. Verificando tabla TB...")
import openpyxl
wb = openpyxl.load_workbook(output)

table_found = False
table_sheet_name = None

for sheet in wb.worksheets:
    if sheet.tables:
        for table in sheet.tables.values():
            if table.name == 'TB':
                table_found = True
                table_sheet_name = sheet.title
                print(f"   ✓ Tabla 'TB' encontrada en hoja '{sheet.title}'")
                print(f"     Rango: {table.ref}")
                # Ver columnas de la tabla
                import re
                col_match = re.findall(r'<tableColumn id="\d+" name="([^"]+)"', table._tostring().decode('utf-8'))
                print(f"     Columnas tabla: {col_match[:10]}")  # Primeras 10
                break
    if table_found:
        break

wb.close()

if not table_found:
    print("   ❌ Tabla TB no encontrada!")
    sys.exit(1)

# Verificar que las columnas de slicer existen en la tabla
print(f"\n6. Verificando columnas para slicers...")
for col in slicers_clean:
    if col in col_match:
        print(f"   ✓ '{col}' existe en tabla")
    else:
        print(f"   ❌ '{col}' NO existe en tabla")
        print(f"      Columnas disponibles: {col_match}")

# Limpiar archivo
print(f"\n7. Limpiando archivo...")
from tools.slicer_injector import clean_xlsx_corrupted_files, repair_with_openpyxl

clean_xlsx_corrupted_files(output)
repair_with_openpyxl(output)
print("   ✓ Limpiado")

# Inyectar slicers usando SOLO xlwings (sin VBS fallback)
print(f"\n8. Inyectando slicers con xlwings...")
try:
    from tools.slicer_injector_xlwings import inject_slicers_xlwings
    
    # Cerrar Excel si está abierto
    import subprocess
    subprocess.run(['taskkill', '/F', '/IM', 'EXCEL.EXE'], capture_output=True)
    import time
    time.sleep(2)
    
    success, msg = inject_slicers_xlwings(
        output,
        slicers_clean,
        'TB',
        'T+G'
    )
    
    print(f"   Resultado: {msg}")
    
    if success:
        # Verificar
        import zipfile
        with zipfile.ZipFile(output) as z:
            slicer_files = [n for n in z.namelist() if 'slicer' in n.lower()]
            print(f"\n9. Verificación final:")
            print(f"   Archivos slicer: {slicer_files}")
            
            if slicer_files:
                print(f"\n✅ ÉXITO: Slicers agregados correctamente")
                print(f"\nAbre el archivo: {output}")
                print(f"Ve a la hoja 'T+G' y verifica los slicers")
            else:
                print(f"\n❌ No se encontraron archivos slicer en el ZIP")
    else:
        print(f"   ❌ Falló: {msg}")
        
except Exception as e:
    print(f"   ❌ Error: {e}")
    import traceback
    traceback.print_exc()

# Limpiar
if os.path.exists(temp):
    os.remove(temp)
