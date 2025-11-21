"""
Prueba rápida de límite - probar valores específicos
"""
import pandas as pd
import numpy as np
import os
import sys
from pathlib import Path
import win32com.client
import zipfile
import tempfile
import shutil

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


def quick_test(n_rows):
    """Prueba rápida con n filas"""
    print(f"\n{'='*60}")
    print(f"🧪 {n_rows:,} FILAS")
    
    np.random.seed(42)
    df = pd.DataFrame({
        'Oficina': np.random.choice(['A', 'B', 'C'], n_rows),
        'Dept': np.random.choice(['X', 'Y'], n_rows),
        'Sat': np.random.choice([1, 2, 3, 4, 5], n_rows),
        'P1': np.random.choice([1, 2, 3, 4, 5], n_rows),
        'P2': np.random.choice([1, 2, 3, 4, 5], n_rows),
        'P3': np.random.choice([1, 2, 3, 4, 5], n_rows),
    })
    
    output = f'TEST_{n_rows}.xlsx'
    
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
        print(f"✅ Generado: {size/1024:.0f} KB")
        
        # Check trash
        with zipfile.ZipFile(output) as z:
            trash = [f for f in z.namelist() if '[trash]' in f]
            charts = [f for f in z.namelist() if 'chart' in f]
            print(f"   Gráficos: {len(charts)}, [trash]: {len(trash)}")
            
            # Clean if needed
            if trash:
                tmp_fd, tmp = tempfile.mkstemp(suffix='.xlsx')
                os.close(tmp_fd)
                with zipfile.ZipFile(output) as zi, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zo:
                    for f in zi.namelist():
                        if not f.startswith('[trash]/'):
                            zo.writestr(f, zi.read(f))
                shutil.move(tmp, output)
                print(f"   🧹 Limpiado")
        
        # Test COM
        try:
            excel = win32com.client.Dispatch('Excel.Application')
            excel.Visible = False
            wb = excel.Workbooks.Open(os.path.abspath(output))
            print(f"✅ ABRE CON COM ✅")
            wb.Close(False)
            excel.Quit()
            os.remove(output)
            return True
        except Exception as e:
            print(f"❌ FALLA COM: {str(e)[:80]}")
            try: excel.Quit()
            except: pass
            if os.path.exists(output):
                os.remove(output)
            return False
            
    except Exception as e:
        print(f"❌ Error: {e}")
        return False


if __name__ == "__main__":
    # Ensure images
    import base64
    png = b'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR4nGNgYAAAAAMAAWgmWQ0AAAAASUVORK5CYII='
    for img in ('fondo.png', 'Matriz_importancia_satisfacion.png', 'formula.png'):
        if not os.path.exists(img):
            with open(img, 'wb') as f:
                f.write(base64.b64decode(png))
    
    # Test specific values
    test_values = [100, 200, 500, 1000, 2000, 5000]
    
    results = {}
    for n in test_values:
        results[n] = quick_test(n)
        import time
        time.sleep(1)
    
    print(f"\n{'='*60}")
    print("📊 RESULTADOS:")
    print(f"{'='*60}")
    for n, success in results.items():
        status = "✅ Funciona" if success else "❌ Falla"
        print(f"{n:>6,} filas: {status}")
    
    # Find limit
    working = [n for n, s in results.items() if s]
    failing = [n for n, s in results.items() if not s]
    
    if working and failing:
        max_working = max(working)
        min_failing = min(failing)
        print(f"\n💡 LÍMITE APROXIMADO:")
        print(f"   Funciona hasta: {max_working:,} filas ✅")
        print(f"   Falla desde: {min_failing:,} filas ❌")
        print(f"   RECOMENDACIÓN: Límite en {max_working:,} filas")
    elif not failing:
        print(f"\n✅ Todos los tamaños probados funcionan!")
    else:
        print(f"\n❌ Todos los tamaños probados fallan!")
