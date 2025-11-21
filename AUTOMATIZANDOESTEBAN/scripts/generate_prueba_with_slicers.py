import pandas as pd
import os
from pathlib import Path
import numpy as np

# Prepare realistic sample data with more questions and variability
np.random.seed(42)
n_rows = 100

df = pd.DataFrame({
    'Oficina': np.random.choice(['Barranquilla', 'Bogotá', 'Cartagena', 'Santa Marta'], n_rows),
    'Departamento': np.random.choice(['Ventas', 'Marketing', 'TI', 'RRHH', 'Finanzas'], n_rows),
    'Satisfacción General': np.random.choice([1, 2, 3, 4, 5], n_rows, p=[0.05, 0.10, 0.20, 0.40, 0.25]),
    'Pregunta1': np.random.choice([1, 2, 3, 4, 5], n_rows, p=[0.05, 0.10, 0.25, 0.35, 0.25]),
    'Pregunta2': np.random.choice([1, 2, 3, 4, 5], n_rows, p=[0.05, 0.15, 0.20, 0.35, 0.25]),
    'Pregunta3': np.random.choice([1, 2, 3, 4, 5], n_rows, p=[0.08, 0.12, 0.25, 0.30, 0.25]),
    'Pregunta4': np.random.choice([1, 2, 3, 4, 5], n_rows, p=[0.05, 0.10, 0.20, 0.40, 0.25]),
    'Pregunta5': np.random.choice([1, 2, 3, 4, 5], n_rows, p=[0.05, 0.10, 0.30, 0.35, 0.20]),
    'Pregunta6': np.random.choice([1, 2, 3, 4, 5], n_rows, p=[0.05, 0.15, 0.20, 0.35, 0.25]),
})

print('=== Generating real report using Generararchivoexcel_prueba.py ===')
script_path = Path(__file__).parent.parent / 'Script de los formatos' / 'Generararchivoexcel_prueba.py'
if not script_path.exists():
    print('Script not found:', script_path)
    raise SystemExit(1)

# Import module
import importlib.util
spec = importlib.util.spec_from_file_location('mod_prueba', str(script_path))
mod = importlib.util.module_from_spec(spec)
import sys
# Ensure project root is on sys.path so `tools` imports resolve
sys.path.insert(0, str(Path(__file__).parent.parent))
# Some legacy format scripts import `excel_exporter_signature` from tools.generator_contract
# Ensure that module exports a noop decorator so the @excel_exporter_signature decoration succeeds.
try:
    import tools.generator_contract as _gcontract
    _gcontract.excel_exporter_signature = lambda f: f
except Exception:
    # If import fails, create a minimal shim in sys.modules
    import types
    shim = types.SimpleNamespace()
    shim.ExportParams = None
    shim.excel_exporter_signature = lambda f: f
    import sys as _sys
    _sys.modules['tools.generator_contract'] = shim
spec.loader.exec_module(mod)

# Build ExportParams
from tools.generator_contract import ExportParams
params = ExportParams(
    data=df,
    output_path='PRUEBA_REAL.xlsx',
    meta={
        'numerodepoblacion': len(df) * 2,  # población estimada mayor que muestra
        'preguntas': ['Pregunta1', 'Pregunta2', 'Pregunta3', 'Pregunta4', 'Pregunta5', 'Pregunta6'],
        'general': 'Satisfacción General',
        'comentarios': [],
        'oficina': 'PRUEBA',
        'proceso': 'PRUEBA',
        'periodo': '2025-Q1',
        'tipos_grafica': {}
    },
    options={}
)

# Call the exporter
try:
    # Ensure example images referenced by the script exist (create tiny placeholder if missing)
    import base64
    png_b64 = b'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR4nGNgYAAAAAMAAWgmWQ0AAAAASUVORK5CYII='
    for img in ('fondo.png', 'Matriz_importancia_satisfacion.png', 'formula.png'):
        if not os.path.exists(img):
            with open(img, 'wb') as f:
                f.write(base64.b64decode(png_b64))

    mod.excel_exportar(params)
    print('✓ Report generated: PRUEBA_REAL.xlsx')
except Exception as e:
    print('❌ Error running exporter:', e)
    raise

# Inject slicers
try:
    from tools.slicer_injector import inject_slicers_into_existing_file
    print('\n📊 Injecting slicers...')
    success, message = inject_slicers_into_existing_file(
        file_path='PRUEBA_REAL.xlsx',
        slicer_columns=['Oficina','Departamento'],
        table_name='TB',
        target_sheet='T+G'
    )
    print('Inject result:', success, message)
except Exception as e:
    print('❌ Error injecting slicers:', e)
    raise

# Run inspection
print('\n🔎 Inspecting generated file')
from scripts.inspect_generated import *
