import sys
import os
import pandas as pd
import importlib.util
import re

# Añadir proyecto al path
project_root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if project_root not in sys.path:
    sys.path.insert(0, project_root)

from tools.generator_contract import ExportParams

# Leer dataset
dataset_path = r"C:\Users\ecpereira\OneDrive - Universidad del Norte\General - EQUIPO IM PLANEACIÓN\PRACTICANTE\2025\2025-30\AUTOMATIZANDOESTEBAN (1)\AUTOMATIZANDOESTEBAN\Tba.xlsx"
print(f"📂 Cargando dataset: {dataset_path}")
df = pd.read_excel(dataset_path)

print(f"✓ Dataset cargado: {len(df)} filas, {len(df.columns)} columnas")
print(f"Columnas: {list(df.columns)}")

# Detectar preguntas (valores 1-5, No Aplica)
posibles_valores = {"1", "2", "3", "4", "5", "No Aplica"}
columnas_pregunta = []
nombre_columna_general = ""

for col in df.columns:
    valores = set(df[col].dropna().astype(str).unique())
    contiene_valores = valores.issubset(posibles_valores) or len(valores.intersection(posibles_valores)) >= 3
    es_general = "general" in col.lower()
    
    if contiene_valores and not es_general:
        columnas_pregunta.append(col)
    elif es_general:
        nombre_columna_general = col

print(f"✓ Preguntas detectadas: {len(columnas_pregunta)}")
if nombre_columna_general:
    print(f"✓ Columna general: {nombre_columna_general}")

# Sanitizar nombres de columnas
column_mapping = {}
sanitized_columns = []
for col in df.columns:
    sanitized = re.sub(r'[^a-zA-Z0-9_\sáéíóúÁÉÍÓÚñÑ]', '', col)
    sanitized = re.sub(r'\s+', '_', sanitized)
    sanitized = sanitized.strip('_')
    if sanitized in sanitized_columns:
        counter = 2
        while f"{sanitized}_{counter}" in sanitized_columns:
            counter += 1
        sanitized = f"{sanitized}_{counter}"
    column_mapping[col] = sanitized
    sanitized_columns.append(sanitized)

df_sanitized = df.copy()
df_sanitized.columns = sanitized_columns

# Actualizar nombres sanitizados
columnas_pregunta_sanitized = [column_mapping[c] for c in columnas_pregunta]
nombre_columna_general_sanitized = column_mapping.get(nombre_columna_general, nombre_columna_general)

# Columnas para slicers (según usuario: auxiliar y servicio dado)
slicer_columns_original = []
for col in df.columns:
    if 'auxiliar' in col.lower() or 'servicio' in col.lower():
        slicer_columns_original.append(col)

slicer_columns_sanitized = [column_mapping[c] for c in slicer_columns_original]
print(f"✓ Columnas para slicers: {slicer_columns_original}")
print(f"  Sanitizadas: {slicer_columns_sanitized}")

# Generar el archivo
output_name = "Informe_TBA"
ruta_script = os.path.join(project_root, "Script de los formatos", "Generararchivoexcel_prueba.py")

spec = importlib.util.spec_from_file_location("modulo_base", ruta_script)
modulo = importlib.util.module_from_spec(spec)
spec.loader.exec_module(modulo)

params = ExportParams(
    data=df_sanitized,
    output_path=output_name,
    meta={
        'numerodepoblacion': len(df_sanitized),
        'preguntas': columnas_pregunta_sanitized,
        'comentarios': [],
        'general': nombre_columna_general_sanitized,
        'oficina': 'TBA',
        'proceso': 'Servicio General',
        'periodo': '2025-1',
        'tipos_grafica': {}
    },
    options={}
)

print(f"\n📊 Generando informe con {len(columnas_pregunta_sanitized)} preguntas...")
modulo.excel_exportar(params)
ruta_salida = os.path.abspath(f"{output_name}.xlsx")
print(f"✓ Informe generado: {ruta_salida}")

# Esperar liberación del archivo
import time
time.sleep(3)

# Inyectar slicers
if slicer_columns_sanitized:
    print(f"\n🎛️ Inyectando slicers: {slicer_columns_sanitized}")
    from tools.slicer_injector import inject_slicers_into_existing_file
    
    success, message = inject_slicers_into_existing_file(
        ruta_salida,
        slicer_columns_sanitized,
        table_name='TB',
        target_sheet='T+G'
    )
    
    print(f"\n{'✓' if success else '✗'} Resultado inyección:")
    print(message)
else:
    print("⚠️ No se encontraron columnas para slicers")
