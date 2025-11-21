"""
Prueba binaria para encontrar el límite exacto de filas donde xlsxwriter falla
"""
import pandas as pd
import numpy as np
import os
import sys
from pathlib import Path
import win32com.client
import time

# Setup paths
sys.path.insert(0, str(Path(__file__).parent))
script_path = Path(__file__).parent / 'Script de los formatos' / 'Generararchivoexcel_prueba.py'

# Import generator
import importlib.util
spec = importlib.util.spec_from_file_location('mod_prueba', str(script_path))
mod = importlib.util.module_from_spec(spec)

# Setup contract shim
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


def test_row_count(n_rows):
    """
    Genera un archivo con n_rows filas y prueba si se puede abrir con COM
    
    Returns:
        tuple: (success, file_size, error_msg)
    """
    print(f"\n{'='*60}")
    print(f"🧪 PROBANDO CON {n_rows:,} FILAS")
    print(f"{'='*60}")
    
    # Generate data
    np.random.seed(42)
    df = pd.DataFrame({
        'Oficina': np.random.choice(['Barranquilla', 'Bogotá', 'Cartagena', 'Santa Marta'], n_rows),
        'Departamento': np.random.choice(['Ventas', 'Marketing', 'TI', 'RRHH', 'Finanzas'], n_rows),
        'Satisfacción General': np.random.choice([1, 2, 3, 4, 5], n_rows),
        'Pregunta1': np.random.choice([1, 2, 3, 4, 5], n_rows),
        'Pregunta2': np.random.choice([1, 2, 3, 4, 5], n_rows),
        'Pregunta3': np.random.choice([1, 2, 3, 4, 5], n_rows),
        'Pregunta4': np.random.choice([1, 2, 3, 4, 5], n_rows),
        'Pregunta5': np.random.choice([1, 2, 3, 4, 5], n_rows),
        'Pregunta6': np.random.choice([1, 2, 3, 4, 5], n_rows),
    })
    
    output_file = f'TEST_LIMIT_{n_rows}.xlsx'
    
    # Generate Excel
    params = ExportParams(
        data=df,
        output_path=output_file,
        meta={
            'numerodepoblacion': len(df) * 2,
            'preguntas': ['Pregunta1', 'Pregunta2', 'Pregunta3', 'Pregunta4', 'Pregunta5', 'Pregunta6'],
            'general': 'Satisfacción General',
            'comentarios': [],
            'oficina': 'TEST',
            'proceso': 'TEST',
            'periodo': '2025-Q1',
            'tipos_grafica': {}
        },
        options={}
    )
    
    try:
        mod.excel_exportar(params)
        print(f"✅ Archivo generado: {output_file}")
    except Exception as e:
        print(f"❌ Error generando: {e}")
        return False, 0, str(e)
    
    # Check file size
    file_size = os.path.getsize(output_file)
    print(f"📦 Tamaño: {file_size:,} bytes ({file_size/1024:.1f} KB)")
    
    # Check for [trash] files
    import zipfile
    with zipfile.ZipFile(output_file) as z:
        trash_files = [f for f in z.namelist() if f.startswith('[trash]/')]
        total_files = len(z.namelist())
        charts = [f for f in z.namelist() if 'chart' in f]
        
        print(f"📊 Archivos internos: {total_files}")
        print(f"📈 Gráficos: {len(charts)}")
        print(f"🗑️  Archivos [trash]/: {len(trash_files)}")
    
    # Clean [trash] files if present
    if trash_files:
        print(f"🧹 Limpiando {len(trash_files)} archivos corruptos...")
        import tempfile
        import shutil
        
        tmp_fd, tmp_path = tempfile.mkstemp(suffix='.xlsx')
        os.close(tmp_fd)
        
        with zipfile.ZipFile(output_file) as z_in:
            with zipfile.ZipFile(tmp_path, 'w', zipfile.ZIP_DEFLATED) as z_out:
                for f in z_in.namelist():
                    if not f.startswith('[trash]/'):
                        z_out.writestr(f, z_in.read(f))
        
        shutil.move(tmp_path, output_file)
        print(f"✅ Archivo limpiado")
    
    # Test with COM
    print(f"🔧 Probando apertura con Excel COM...")
    try:
        excel = win32com.client.Dispatch('Excel.Application')
        excel.Visible = False
        
        abs_path = os.path.abspath(output_file)
        wb = excel.Workbooks.Open(abs_path)
        
        print(f"✅✅✅ ÉXITO: Se abre con COM")
        
        wb.Close(False)
        excel.Quit()
        
        # Cleanup
        os.remove(output_file)
        
        return True, file_size, None
        
    except Exception as e:
        error_msg = str(e)
        print(f"❌ FALLA: No se abre con COM")
        print(f"   Error: {error_msg[:100]}")
        
        try:
            excel.Quit()
        except:
            pass
        
        # Cleanup
        if os.path.exists(output_file):
            os.remove(output_file)
        
        return False, file_size, error_msg


def binary_search_limit():
    """
    Búsqueda binaria para encontrar el límite exacto
    """
    print("\n" + "="*60)
    print("🎯 BÚSQUEDA BINARIA DEL LÍMITE DE FILAS")
    print("="*60)
    
    # Sabemos que 93 funciona y 12000 falla
    min_working = 93
    max_failing = 12000
    
    results = []
    
    # Primero confirmar los extremos
    print("\n📌 CONFIRMANDO EXTREMOS...")
    
    success_min, size_min, _ = test_row_count(min_working)
    results.append((min_working, success_min, size_min))
    
    time.sleep(2)
    
    success_max, size_max, _ = test_row_count(max_failing)
    results.append((max_failing, success_max, size_max))
    
    if not success_min:
        print("\n⚠️ ERROR: El mínimo conocido (93) también falla!")
        return
    
    if success_max:
        print("\n⚠️ SORPRESA: El máximo (12000) funciona!")
        return
    
    # Búsqueda binaria
    print("\n🔍 INICIANDO BÚSQUEDA BINARIA...")
    
    low = min_working
    high = max_failing
    
    while high - low > 50:  # Precisión de 50 filas
        mid = (low + high) // 2
        
        time.sleep(2)
        success, size, _ = test_row_count(mid)
        results.append((mid, success, size))
        
        if success:
            low = mid
            print(f"✅ {mid} funciona → Buscando más arriba")
        else:
            high = mid
            print(f"❌ {mid} falla → Buscando más abajo")
    
    # Resultado final
    print("\n" + "="*60)
    print("🎯 RESULTADO FINAL")
    print("="*60)
    print(f"✅ LÍMITE MÁXIMO QUE FUNCIONA: ~{low:,} filas")
    print(f"❌ PRIMER VALOR QUE FALLA: ~{high:,} filas")
    print(f"\n📊 RESUMEN DE PRUEBAS:")
    print(f"{'Filas':<10} {'Resultado':<12} {'Tamaño (KB)':<15}")
    print("-" * 40)
    
    for rows, success, size in sorted(results):
        status = "✅ Funciona" if success else "❌ Falla"
        print(f"{rows:<10,} {status:<12} {size/1024:>10.1f} KB")
    
    return low


if __name__ == "__main__":
    # Ensure images exist
    import base64
    png_b64 = b'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR4nGNgYAAAAAMAAWgmWQ0AAAAASUVORK5CYII='
    for img in ('fondo.png', 'Matriz_importancia_satisfacion.png', 'formula.png'):
        if not os.path.exists(img):
            with open(img, 'wb') as f:
                f.write(base64.b64decode(png_b64))
    
    try:
        limit = binary_search_limit()
        
        if limit:
            print(f"\n💡 RECOMENDACIÓN:")
            print(f"   Establecer límite en: {limit:,} filas")
            print(f"   Con margen de seguridad: {int(limit * 0.8):,} filas")
    
    except KeyboardInterrupt:
        print("\n\n⚠️ Prueba interrumpida por el usuario")
    except Exception as e:
        print(f"\n❌ Error en prueba: {e}")
        import traceback
        traceback.print_exc()
