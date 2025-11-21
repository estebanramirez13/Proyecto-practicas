"""
Test final: Generar informe con PivotTable + Slicers dinámicos
"""
import pandas as pd
import os
import sys

os.chdir(r"C:\Users\ecpereira\OneDrive - Universidad del Norte\General - EQUIPO IM PLANEACIÓN\PRACTICANTE\2025\2025-30\AUTOMATIZANDOESTEBAN (1)\AUTOMATIZANDOESTEBAN")
sys.path.insert(0, os.getcwd())

print("=" * 60)
print("TEST: INFORME CON PIVOT + SLICERS")
print("=" * 60)

# 1. Cargar datos
print("\n1. Cargando Tba.xlsx...")
df = pd.read_excel('Tba.xlsx')
print(f"   ✓ {len(df)} filas cargadas")

# 2. Sanitizar columnas
import re
def sanitize(name):
    name = str(name).strip()
    name = re.sub(r'[^\w\s]', '', name)
    name = re.sub(r'\s+', '_', name)
    return name

mapping = {col: sanitize(col) for col in df.columns}
df_clean = df.rename(columns=mapping)

# 3. Configurar
preguntas = ['1', '2', '3']
general = 'General'
slicers = ['El auxiliar del almacén que lo atendió fue', 'Servicio Recibido']

preguntas_clean = [mapping[p] for p in preguntas]
general_clean = mapping[general]
slicers_clean = [mapping[s] for s in slicers]

print(f"\n2. Configuración:")
print(f"   Preguntas: {preguntas_clean}")
print(f"   General: {general_clean}")
print(f"   Slicers: {slicers_clean}")

# 4. Generar informe
print(f"\n3. Generando informe...")
output = 'INFORME_PIVOT_TEST.xlsx'

from tools.generator_contract import ExportParams
import importlib.util

spec = importlib.util.spec_from_file_location(
    "gen", 
    os.path.join(os.getcwd(), 'Script de los formatos', 'Generararchivoexcel_Almacen.py')
)
gen = importlib.util.module_from_spec(spec)
spec.loader.exec_module(gen)

params = ExportParams(
    data=df_clean,
    output_path=output,
    meta={
        'Preguntas': preguntas_clean,
        'general': general_clean,
        'oficina': 'ALMACEN - TEST PIVOT',
        'proceso': 'Prueba Slicers Dinámicos',
        'columnas_observaciones': []
    }
)

gen.excel_exportar(params)
print(f"   ✓ Informe base generado: {output}")

# 5. Agregar PivotTable + Slicers
print(f"\n4. Agregando PivotTable + Slicers...")

from agregar_pivot_slicers import agregar_pivot_dinamico

try:
    success = agregar_pivot_dinamico(
        ruta_archivo=output,
        columnas_slicer=slicers_clean,
        columna_valores=general_clean
    )
    
    if success:
        print(f"   ✅ PivotTable + Slicers agregados exitosamente")
    else:
        print(f"   ❌ Falló la agregación de slicers")
        
except Exception as e:
    print(f"   ❌ Error: {e}")
    import traceback
    traceback.print_exc()

# 6. Verificar archivo final
if os.path.exists(output):
    size = os.path.getsize(output)
    print(f"\n5. Archivo final:")
    print(f"   📁 {output}")
    print(f"   📊 Tamaño: {size:,} bytes")
    
    # Inspeccionar contenido
    print(f"\n6. Verificando contenido...")
    import openpyxl
    wb = openpyxl.load_workbook(output)
    
    print(f"   Hojas: {wb.sheetnames}")
    
    # Verificar tabla TB
    for sheet in wb.worksheets:
        if sheet.tables:
            for table in sheet.tables.values():
                print(f"   ✓ Tabla '{table.name}' en hoja '{sheet.title}'")
    
    wb.close()
    
    print(f"\n{'=' * 60}")
    print(f"✅ LISTO: {output}")
    print(f"{'=' * 60}")
    print(f"\nAbre el archivo en Excel:")
    print(f"1. Ve a la hoja T+G")
    print(f"2. Verás los slicers (filtros) arriba")
    print(f"3. Selecciona un valor en el slicer")
    print(f"4. La PivotTable y los datos se filtrarán")
    print(f"{'=' * 60}")
else:
    print(f"\n❌ Error: No se generó el archivo")
