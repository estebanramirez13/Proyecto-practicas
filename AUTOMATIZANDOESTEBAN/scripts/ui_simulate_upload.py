"""
Simula el flujo que la UI (Cargue.py) ejecuta cuando el usuario sube un archivo y pulsa "Generar Informe".
Imprime los mensajes equivalentes a los que verías en la UI.
"""
import os
import pandas as pd
import zipfile
import json
import datetime
from pathlib import Path
import sys

# Ensure project root is on sys.path so 'tools' imports resolve like in the app
sys.path.insert(0, str(Path(__file__).parent.parent))

HERE = Path(__file__).parent.parent
os.chdir(HERE)

FILENAME = 'PRUEBA_REAL.xlsx'
print(f"Simulación UI -> archivo subido: {FILENAME}\n")

# 1) Leer archivo (simula el file_uploader + number_input header=1)
header_row = 1
try:
    df = pd.read_excel(FILENAME, header=header_row-1)
    print(f"✅ Archivo cargado exitosamente (encabezado en fila {header_row})")
except Exception as e:
    print(f"❌ Error al leer el archivo: {e}")
    raise SystemExit(1)

# 2) Detección automática de columnas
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
print(f"ℹ️ Preguntas detectadas: {len(columnas_pregunta)} -> {columnas_pregunta}")
if nombre_columna_general:
    print(f"ℹ️ Columna general detectada: {nombre_columna_general}")

# 3) Simular selección en UI: oficina, proceso, modo
oficina = 'PRUEBA'
proceso = 'PRUEBA'
modo = '🎛️ Con filtros dinámicos (slicers interactivos)'
print(f"Modo seleccionado: {modo}")

# 4) Si elige slicers, detectar columnas candidatas para slicers
slicer_columns = []
if modo.startswith('🎛️'):
    columnas_disponibles_para_filtros = []
    palabras_obs = ['comentario','sugerencia','observacion']
    columnas_obs = [c for c in df.columns if any(p in c.lower() for p in palabras_obs)]
    for col in df.columns:
        if col in columnas_pregunta or col == nombre_columna_general or col in columnas_obs:
            continue
        if pd.api.types.is_numeric_dtype(df[col]):
            continue
        if df[col].nunique() > 50:
            continue
        columnas_disponibles_para_filtros.append(col)
    print(f"Columnas candidatas para slicers: {columnas_disponibles_para_filtros}")
    # Simular que el usuario selecciona Oficina y Departamento si están presentes
    for want in ('Oficina','Departamento'):
        if want in columnas_disponibles_para_filtros:
            slicer_columns.append(want)
    print(f"Columnas elegidas como slicers: {slicer_columns}")

# 5) Simular sanitización de columnas (como hace Cargue.py)
import re
column_mapping = {}
sanitized_columns = []
for col in df.columns:
    sanitized = re.sub(r'[^a-zA-Z0-9_\sáéíóúÁÉÍÓÚñÑ]','', col)
    sanitized = re.sub(r'\s+','_', sanitized).strip('_')
    if sanitized in sanitized_columns:
        counter = 2
        while f"{sanitized}_{counter}" in sanitized_columns:
            counter += 1
        sanitized = f"{sanitized}_{counter}"
    column_mapping[col] = sanitized
    sanitized_columns.append(sanitized)
print(f"🔧 Columnas sanitizadas (ejemplos): {dict(list(column_mapping.items())[:5])}")

# 6) Simular la generación: en este caso ya existe PRUEBA_REAL.xlsx, así que simulamos el paso de espera y chequear archivos internos
ruta_salida = os.path.abspath(FILENAME)
print("⏳ Simulando generación / espera de liberación de archivo...")
import time
time.sleep(1)

# 7) Contar charts y detectar [trash]/
chart_count = 0
contains_trash = False
try:
    with zipfile.ZipFile(ruta_salida) as z:
        namelist = z.namelist()
        chart_count = len([n for n in namelist if n.startswith('xl/charts/')])
        contains_trash = any(n.startswith('[trash]/') for n in namelist)
except Exception as e:
    print('⚠️ No fue posible inspeccionar el ZIP interno:', e)
print(f"Info del archivo: charts={chart_count}, contains_trash={contains_trash}, size={os.path.getsize(ruta_salida)} bytes")

# 8) Decidir intentar inyectar slicers (usar mismos umbrales que Cargue.py)
MAX_ROWS_FOR_SLICERS = 2500
MAX_QUESTIONS_FOR_SLICERS = 50
num_rows = len(df)
num_questions = len(columnas_pregunta)
will_attempt = not (num_rows > MAX_ROWS_FOR_SLICERS or num_questions > MAX_QUESTIONS_FOR_SLICERS or contains_trash)
print(f"Decisión previa: rows={num_rows} (limit {MAX_ROWS_FOR_SLICERS}), questions={num_questions} (limit {MAX_QUESTIONS_FOR_SLICERS})")

if will_attempt and chart_count >= 40:
    print(f"⚠️ Aviso: {chart_count} gráficos — la UI mostraría checkbox para forzar.")
    # Simular que el usuario NO fuerza
    forced_by_user = False
    if not forced_by_user:
        will_attempt = False
        print('El informe se generó pero sin slicers (usuario no forzó).')

# 9) Registrar telemetría (simulada)
telemetry = {
    'timestamp': datetime.datetime.utcnow().isoformat()+'Z',
    'oficina': oficina,
    'num_rows': int(num_rows),
    'num_questions': int(num_questions),
    'chart_count': int(chart_count),
    'file_size_bytes': int(os.path.getsize(ruta_salida)),
    'slicers_requested': True,
    'slicers_attempted': bool(will_attempt),
    'forced_by_user': False,
    'reason_skipped': None if will_attempt else 'chart_count_or_policy'
}
print('📋 Telemetría registrada (simulada):', json.dumps(telemetry, ensure_ascii=False))

# 10) Intentar inyectar si corresponde
if will_attempt and slicer_columns:
    print('\n🎛️ Intentando inyectar slicers...')
    from tools.slicer_injector import inject_slicers_into_existing_file
    success, message = inject_slicers_into_existing_file(
        file_path=ruta_salida,
        slicer_columns=[column_mapping.get(c,c) for c in slicer_columns],
        table_name='TB',
        target_sheet='T+G'
    )
    if success:
        print('✅ Inyección completada:', message)
    else:
        print('⚠️ Inyección fallida:', message)
else:
    print('\nℹ️ No se intentó inyectar slicers (según heurística o ausencia de columnas)')

print('\n🟢 Simulación UI completa.')
