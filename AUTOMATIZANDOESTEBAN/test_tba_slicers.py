"""
Script para generar informe con slicers del archivo Tba.xlsx
"""
import pandas as pd
import os
import sys

# Agregar directorio raíz al path
HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)

from tools.column_sanitizer import ensure_columns

# 1. Cargar datos
print("📂 Cargando Tba.xlsx...")
df = pd.read_excel('Tba.xlsx')
print(f"✓ Cargado: {len(df)} filas")

# 2. Configurar columnas
columnas_preguntas = ['1', '2', '3']
columna_general = 'General'
columnas_slicers = ['El auxiliar del almacén que lo atendió fue', 'Servicio Recibido']

print(f"Preguntas: {columnas_preguntas}")
print(f"General: {columna_general}")
print(f"Slicers: {columnas_slicers}")

# 3. Sanitizar nombres de columnas
print("\n🔧 Sanitizando nombres...")
import re

def sanitize_column_name(name):
    """Sanitiza nombres de columnas para Excel"""
    if pd.isna(name):
        return "Unnamed"
    name = str(name).strip()
    # Reemplazar espacios y caracteres especiales
    name = re.sub(r'[^\w\s]', '', name)
    name = re.sub(r'\s+', '_', name)
    return name

# Crear mapping de nombres
column_mapping = {}
for col in df.columns:
    sanitized = sanitize_column_name(col)
    column_mapping[col] = sanitized

# Aplicar sanitización
df_sanitized = df.rename(columns=column_mapping)

print("Mapping:")
for old, new in column_mapping.items():
    if old != new:
        print(f"  '{old}' -> '{new}'")

# Obtener nombres sanitizados
preguntas_sanitized = [column_mapping.get(c, c) for c in columnas_preguntas]
general_sanitized = column_mapping.get(columna_general, columna_general)
slicers_sanitized = [column_mapping.get(c, c) for c in columnas_slicers]

print(f"\nPreguntas sanitizadas: {preguntas_sanitized}")
print(f"Slicers sanitizados: {slicers_sanitized}")

# 4. Guardar dataset sanitizado
temp_file = 'Tba_sanitized.xlsx'
df_sanitized.to_excel(temp_file, index=False)
print(f"✓ Dataset sanitizado guardado: {temp_file}")

# 5. Generar informe (usando el generador de Almacen como ejemplo)
print("\n📊 Generando informe...")
output_file = 'INFORME_TBA_CON_SLICERS.xlsx'

# Importar el generador
import importlib.util
from tools.generator_contract import ExportParams

script_path = os.path.join(HERE, 'Script de los formatos', 'Generararchivoexcel_Almacen.py')
spec = importlib.util.spec_from_file_location("generator", script_path)
generator_module = importlib.util.module_from_spec(spec)
spec.loader.exec_module(generator_module)

# Preparar params
params = ExportParams(
    data=df_sanitized,
    output_path=output_file,
    meta={
        'Preguntas': preguntas_sanitized,
        'general': general_sanitized,
        'oficina': 'ALMACEN TEST',
        'proceso': 'Prueba con slicers',
        'columnas_observaciones': []
    },
    options={}
)

# Ejecutar generación
generator_module.excel_exportar(params)

print(f"✓ Informe generado: {output_file}")

# 6. Limpiar archivo (remover [trash]/)
print("\n🧹 Limpiando archivo...")
from tools.slicer_injector import clean_xlsx_corrupted_files, repair_with_openpyxl

if clean_xlsx_corrupted_files(output_file):
    print("✓ Archivo limpiado")
    if repair_with_openpyxl(output_file):
        print("✓ Archivo reparado")

# 7. Agregar slicers
print("\n🎛️ Agregando slicers...")
from tools.slicer_injector import inject_slicers_into_existing_file

success, message = inject_slicers_into_existing_file(
    file_path=output_file,
    slicer_columns=slicers_sanitized,
    table_name="TB",
    target_sheet="T+G"
)

if success:
    print(f"✅ {message}")
else:
    print(f"❌ {message}")

# 8. Verificar slicers
print("\n🔍 Verificando slicers en el archivo...")
import zipfile
with zipfile.ZipFile(output_file, 'r') as z:
    # Buscar SlicerCaches
    if 'xl/slicerCaches/slicerCache1.xml' in z.namelist():
        cache_content = z.read('xl/slicerCaches/slicerCache1.xml').decode('utf-8', errors='ignore')
        print("✓ SlicerCache encontrado")
        
        # Extraer nombre del slicer
        import re
        name_match = re.search(r'name="([^"]+)"', cache_content)
        if name_match:
            print(f"  Nombre: {name_match.group(1)}")
    
    # Buscar Slicers en la hoja
    sheet_files = [n for n in z.namelist() if 'xl/worksheets/sheet' in n]
    for sheet_file in sheet_files:
        content = z.read(sheet_file).decode('utf-8', errors='ignore')
        if 'slicer' in content.lower():
            sheet_name = sheet_file.split('/')[-1]
            print(f"✓ Slicers encontrados en: {sheet_name}")

print(f"\n✅ LISTO: {output_file}")
print("Abre el archivo en Excel y verifica los slicers en la hoja 'T+G'")

# Limpiar archivos temporales
if os.path.exists(temp_file):
    os.remove(temp_file)
