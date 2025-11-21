"""
Prueba: Límite de COLUMNAS/PREGUNTAS (no filas)
"""
import pandas as pd
import numpy as np
import os
import sys
from pathlib import Path
import zipfile

sys.path.insert(0, str(Path(__file__).parent))
script_path = Path(__file__).parent / 'Script de los formatos' / 'Generararchivoexcel_prueba.py'

import importlib.util
spec = importlib.util.spec_from_file_location('mod_prueba', str(script_path))
mod = importlib.util.module_from_spec(spec)

try:
    import tools.generator_contract as _gcontract
    _gcontract.excel_exporter_signature = lambda f: f
except Exception:
    import types
    shim = types.SimpleNamespace()
    shim.ExportParams = None
    shim.excel_exporter_signature = lambda f: f
    sys.modules['tools.generator_contract'] = shim

spec.loader.exec_module(mod)
from tools.generator_contract import ExportParams


def test_columns(n_cols):
    """Prueba con N columnas (preguntas)"""
    np.random.seed(42)
    
    # Crear dataset con n_cols preguntas
    data = {
        'Oficina': np.random.choice(['A', 'B'], 100),
        'Dept': np.random.choice(['X', 'Y'], 100),
        'Sat': np.random.choice([1, 2, 3, 4, 5], 100),
    }
    
    # Agregar N preguntas
    preguntas = []
    for i in range(1, n_cols + 1):
        col_name = f'P{i}'
        data[col_name] = np.random.choice([1, 2, 3, 4, 5], 100)
        preguntas.append(col_name)
    
    df = pd.DataFrame(data)
    output = f'TEST_COLS_{n_cols}.xlsx'
    
    params = ExportParams(
        data=df, output_path=output,
        meta={'numerodepoblacion': 200, 'preguntas': preguntas,
              'general': 'Sat', 'comentarios': [], 'oficina': 'T', 'proceso': 'T',
              'periodo': '2025', 'tipos_grafica': {}},
        options={}
    )
    
    try:
        mod.excel_exportar(params)
        size = os.path.getsize(output)
        
        with zipfile.ZipFile(output) as z:
            trash = [f for f in z.namelist() if '[trash]' in f]
            charts = [f for f in z.namelist() if 'chart' in f]
            
            has_trash = len(trash) > 0
            
            print(f"{n_cols:>3} preguntas: {size/1024:>6.0f}KB | Charts: {len(charts):>3} | [trash]: {len(trash):>2} {'❌' if has_trash else '✅'}")
            
        os.remove(output)
        return not has_trash
        
    except Exception as e:
        print(f"{n_cols:>3} preguntas: ERROR - {str(e)[:40]}")
        return False


if __name__ == "__main__":
    import base64
    png = b'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR4nGNgYAAAAAMAAWgmWQ0AAAAASUVORK5CYII='
    for img in ('fondo.png', 'Matriz_importancia_satisfacion.png', 'formula.png'):
        if not os.path.exists(img):
            with open(img, 'wb') as f:
                f.write(base64.b64decode(png))
    
    print("="*70)
    print("🔍 PRUEBA: LÍMITE DE PREGUNTAS/COLUMNAS (100 filas fijas)")
    print("="*70)
    
    # Probar diferentes cantidades de preguntas
    test_values = [5, 10, 15, 20, 25, 30, 40, 50, 60, 70]
    
    results = {}
    for n in test_values:
        results[n] = test_columns(n)
    
    print("="*70)
    print("\n📊 RESULTADO:")
    
    no_trash = [n for n, clean in results.items() if clean]
    with_trash = [n for n, clean in results.items() if not clean]
    
    if no_trash and with_trash:
        max_clean = max(no_trash)
        min_trash = min(with_trash)
        print(f"✅ SIN [trash]/ hasta: {max_clean} preguntas")
        print(f"❌ CON [trash]/ desde: {min_trash} preguntas")
        print(f"\n💡 LÍMITE DE PREGUNTAS: {max_clean}")
