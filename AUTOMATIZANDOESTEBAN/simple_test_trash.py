"""
Prueba SIMPLE - solo verifica archivos [trash]/ sin COM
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


def simple_test(n_rows):
    """Solo genera y verifica estructura"""
    np.random.seed(42)
    df = pd.DataFrame({
        'Oficina': np.random.choice(['A', 'B', 'C'], n_rows),
        'Dept': np.random.choice(['X', 'Y'], n_rows),
        'Sat': np.random.choice([1, 2, 3, 4, 5], n_rows),
        'P1': np.random.choice([1, 2, 3, 4, 5], n_rows),
        'P2': np.random.choice([1, 2, 3, 4, 5], n_rows),
        'P3': np.random.choice([1, 2, 3, 4, 5], n_rows),
    })
    
    output = f'SIMPLE_TEST_{n_rows}.xlsx'
    
    params = ExportParams(
        data=df, output_path=output,
        meta={'numerodepoblacion': len(df)*2, 'preguntas': ['P1','P2','P3'],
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
            total = len(z.namelist())
            
            has_trash = len(trash) > 0
            
            print(f"{n_rows:>6,} filas: {size/1024:>6.0f}KB | Charts: {len(charts):>3} | Files: {total:>3} | [trash]: {len(trash):>2} {'❌' if has_trash else '✅'}")
            
        os.remove(output)
        return not has_trash
        
    except Exception as e:
        print(f"{n_rows:>6,} filas: ERROR - {str(e)[:50]}")
        return False


if __name__ == "__main__":
    # Ensure images
    import base64
    png = b'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR4nGNgYAAAAAMAAWgmWQ0AAAAASUVORK5CYII='
    for img in ('fondo.png', 'Matriz_importancia_satisfacion.png', 'formula.png'):
        if not os.path.exists(img):
            with open(img, 'wb') as f:
                f.write(base64.b64decode(png))
    
    print("="*80)
    print("🔍 ANÁLISIS DE ARCHIVOS [trash]/ POR TAMAÑO DE DATASET")
    print("="*80)
    print(f"{'Filas':<8} {'Tamaño':<8} {'Charts':<9} {'Files':<7} {'[trash]':<10} {'Estado'}")
    print("-"*80)
    
    # Test incremental
    test_values = [50, 100, 150, 200, 300, 500, 750, 1000, 1500, 2000, 3000, 5000, 10000]
    
    results = {}
    for n in test_values:
        results[n] = simple_test(n)
    
    print("="*80)
    print("\n📊 RESUMEN:")
    
    no_trash = [n for n, clean in results.items() if clean]
    with_trash = [n for n, clean in results.items() if not clean]
    
    if no_trash and with_trash:
        max_clean = max(no_trash)
        min_trash = min(with_trash)
        print(f"✅ SIN [trash]/ hasta: {max_clean:,} filas")
        print(f"❌ CON [trash]/ desde: {min_trash:,} filas")
        print(f"\n💡 LÍMITE RECOMENDADO: {max_clean:,} filas")
    elif not with_trash:
        print(f"✅ TODOS los tamaños están limpios (sin [trash]/)")
    else:
        print(f"❌ TODOS los tamaños tienen archivos [trash]/")
