"""
Test end-to-end: Generar archivo con slicers desde cero
Simula exactamente lo que hace la app Streamlit
"""
import pandas as pd
import sys
import os
import time

# Agregar directorio actual al path
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

print("=" * 80)
print("TEST END-TO-END: Generación de informe con slicers")
print("=" * 80)

# 1. Crear datos de prueba
print("\n1️⃣ Creando datos de prueba...")
data = {
    'Oficina': ['Oficina A', 'Oficina B', 'Oficina A', 'Oficina C'] * 10,
    'Departamento': ['Ventas', 'Marketing', 'IT', 'RRHH'] * 10,
    'Satisfacción General': [5, 4, 3, 2] * 10,  # ← VALORES NUMÉRICOS 1-5
    'Pregunta1': [5, 4, 3, 2] * 10,
    'Pregunta2': [4, 5, 3, 4] * 10,
    'Pregunta3': [3, 4, 5, 3] * 10,
    'Comentarios': ['Buen servicio', 'Excelente', 'Regular', 'Mejorar atención'] * 10,
}
df = pd.DataFrame(data)
print(f"   ✓ DataFrame creado: {df.shape[0]} filas, {df.shape[1]} columnas")

# 2. Sanitizar columnas (simular lo que hace Cargue.py)
print("\n2️⃣ Sanitizando nombres de columnas...")
import re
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
print(f"   ✓ Columnas sanitizadas: {list(df_sanitized.columns)}")

# 3. Preparar parámetros
print("\n3️⃣ Preparando parámetros de exportación...")
from tools.generator_contract import ExportParams

preguntas = ['Pregunta1', 'Pregunta2', 'Pregunta3']
comentarios = ['Comentarios']
general = 'Satisfacción_General'
slicer_columns = ['Oficina', 'Departamento']

params = ExportParams(
    data=df_sanitized,
    output_path="TEST_ENDTOEND",
    meta={
        'numerodepoblacion': 100,
        'preguntas': preguntas,
        'comentarios': comentarios,
        'general': general,
        'oficina': 'Test Oficina',
        'proceso': 'Test Proceso',
        'periodo': '2025-Q1',
        'tipos_grafica': {}
    },
    options={}
)
print(f"   ✓ Parámetros creados")

# 4. Generar archivo Excel
print("\n4️⃣ Generando archivo Excel base...")
import importlib.util
spec = importlib.util.spec_from_file_location("modulo_base", "Script de los formatos/Generararchivoexcel_prueba.py")
modulo = importlib.util.module_from_spec(spec)
spec.loader.exec_module(modulo)

modulo.excel_exportar(params)
print(f"   ✓ Archivo generado: TEST_ENDTOEND.xlsx")

# 5. Esperar a que se libere
print("\n5️⃣ Esperando a que el archivo se libere...")
time.sleep(3)

filepath = os.path.abspath("TEST_ENDTOEND.xlsx")
if not os.path.exists(filepath):
    print(f"   ❌ ERROR: Archivo no se generó")
    sys.exit(1)
print(f"   ✓ Archivo existe: {filepath}")

# 6. Verificar disponibilidad
print("\n6️⃣ Verificando disponibilidad del archivo...")
from tools.file_utils import is_file_locked, wait_for_file_unlock

if is_file_locked(filepath):
    print(f"   ⚠️ Archivo bloqueado, esperando...")
    if wait_for_file_unlock(filepath, timeout=10):
        print(f"   ✓ Archivo liberado")
    else:
        print(f"   ❌ Timeout - archivo sigue bloqueado")
        sys.exit(1)
else:
    print(f"   ✓ Archivo disponible")

# 7. Inyectar slicers
print("\n7️⃣ Inyectando slicers...")
from tools.slicer_injector import inject_slicers_into_existing_file

success, message = inject_slicers_into_existing_file(
    file_path=filepath,
    slicer_columns=slicer_columns,
    table_name="TB",
    target_sheet="T+G"
)

if success:
    print(f"   ✅ SUCCESS: {message}")
else:
    print(f"   ❌ FAILED: {message}")

# 8. Resultado final
print("\n" + "=" * 80)
if success:
    print("✅ TEST EXITOSO - Informe generado con slicers funcionales")
    print(f"📁 Archivo: {filepath}")
    print("💡 Abre el archivo y verifica que los slicers funcionan")
else:
    print("❌ TEST FALLÓ - Revisar logs arriba")
print("=" * 80)
