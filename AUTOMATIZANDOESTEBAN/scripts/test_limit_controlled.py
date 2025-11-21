"""
Prueba controlada manual para encontrar límite exacto de slicers
Con timeout y análisis detallado de cada archivo
"""
import os
import sys
import pandas as pd
import numpy as np
import zipfile
import time

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from tools.generator_contract import ExportParams
from tools.slicer_injector import inject_slicers_into_existing_file
import importlib.util


def analyze_file(filepath):
    """Analiza el archivo generado"""
    try:
        size_bytes = os.path.getsize(filepath)
        with zipfile.ZipFile(filepath) as z:
            all_files = z.namelist()
            charts = [n for n in all_files if n.startswith('xl/charts/')]
            trash = [n for n in all_files if n.startswith('[trash]/')]
            drawings = [n for n in all_files if 'drawing' in n.lower()]
        
        return {
            'size_mb': round(size_bytes / 1024 / 1024, 2),
            'charts': len(charts),
            'trash': len(trash),
            'drawings': len(drawings)
        }
    except Exception as e:
        return {'error': str(e)}


def test_single_case(num_questions, timeout_seconds=30):
    """
    Prueba un caso específico con timeout
    """
    print(f"\n{'='*70}")
    print(f"TEST: {num_questions} PREGUNTAS")
    print(f"{'='*70}")
    
    # Generar dataset
    np.random.seed(42)
    data = {
        'Oficina': np.random.choice(['A', 'B', 'C'], 100),
        'Departamento': np.random.choice(['X', 'Y', 'Z'], 100),
        'Satisfacción_General': np.random.choice(['1', '2', '3', '4', '5'], 100),
    }
    
    for i in range(1, num_questions + 1):
        data[f'P{i}'] = np.random.choice(['1', '2', '3', '4', '5'], 100)
    
    df = pd.DataFrame(data)
    output_file = f"TEST_{num_questions}Q.xlsx"
    
    try:
        # Generar archivo
        print(f"  [1/4] Generando archivo...")
        script_path = "Script de los formatos/Generararchivoexcel_prueba.py"
        spec = importlib.util.spec_from_file_location("gen", script_path)
        gen_module = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(gen_module)
        
        params = ExportParams(
            data=df,
            output_path=output_file,
            meta={
                'numerodepoblacion': 100,
                'preguntas': [f'P{i}' for i in range(1, num_questions + 1)],
                'comentarios': [],
                'general': 'Satisfacción_General',
                'oficina': 'TEST',
                'proceso': 'LIMITE',
                'periodo': '2025',
                'tipos_grafica': {}
            },
            options={}
        )
        
        gen_module.excel_exportar(params)
        time.sleep(2)  # Esperar liberación
        
        if not os.path.exists(output_file):
            print(f"  ✗ Archivo no generado")
            return None
        
        # Analizar archivo
        print(f"  [2/4] Analizando archivo...")
        analysis = analyze_file(output_file)
        print(f"        → Tamaño: {analysis.get('size_mb', '?')} MB")
        print(f"        → Gráficos: {analysis.get('charts', '?')}")
        print(f"        → [trash]: {analysis.get('trash', '?')}")
        print(f"        → Drawings: {analysis.get('drawings', '?')}")
        
        # Matar Excel antes de inyectar
        print(f"  [3/4] Limpiando procesos Excel...")
        import subprocess
        subprocess.run(['taskkill', '/F', '/IM', 'EXCEL.EXE'], 
                      capture_output=True, timeout=3)
        time.sleep(2)
        
        # Intentar inyectar con timeout
        print(f"  [4/4] Inyectando slicers (timeout: {timeout_seconds}s)...")
        
        import threading
        result = {'success': False, 'message': 'Timeout', 'timed_out': True}
        
        def inject_with_timeout():
            try:
                success, message = inject_slicers_into_existing_file(
                    output_file, ['Oficina', 'Departamento'], 'TB', 'T+G'
                )
                result['success'] = success
                result['message'] = message
                result['timed_out'] = False
            except Exception as e:
                result['message'] = str(e)
                result['timed_out'] = False
        
        thread = threading.Thread(target=inject_with_timeout)
        thread.daemon = True
        thread.start()
        thread.join(timeout=timeout_seconds)
        
        if result['timed_out']:
            # Timeout - matar Excel
            print(f"  ⏱️ TIMEOUT después de {timeout_seconds}s")
            subprocess.run(['taskkill', '/F', '/IM', 'EXCEL.EXE'], 
                          capture_output=True)
            analysis['result'] = 'TIMEOUT'
            return analysis
        
        if result['success']:
            print(f"  ✅ ÉXITO: {result['message']}")
            analysis['result'] = 'SUCCESS'
        else:
            print(f"  ❌ FALLO: {result['message']}")
            analysis['result'] = 'FAIL'
        
        return analysis
        
    except Exception as e:
        print(f"  ❌ ERROR: {e}")
        return {'error': str(e), 'result': 'ERROR'}
    finally:
        # Limpiar
        if os.path.exists(output_file):
            try:
                time.sleep(1)
                os.remove(output_file)
            except:
                pass


def run_manual_tests():
    """
    Ejecuta pruebas manuales controladas
    """
    print("\n" + "="*70)
    print("PRUEBA CONTROLADA MANUAL - LÍMITE DE SLICERS")
    print("="*70)
    
    # Probar casos específicos: 5, 10, 12, 14, 16
    test_cases = [5, 10, 12, 14, 16]
    results = {}
    
    for num_q in test_cases:
        result = test_single_case(num_q, timeout_seconds=45)
        if result:
            results[num_q] = result
        
        # Pequeña pausa entre tests
        print("\n  Esperando 3 segundos antes del siguiente test...")
        time.sleep(3)
    
    # Resumen
    print("\n" + "="*70)
    print("RESUMEN DE RESULTADOS")
    print("="*70)
    
    for num_q, data in results.items():
        status = data.get('result', 'UNKNOWN')
        charts = data.get('charts', '?')
        size = data.get('size_mb', '?')
        trash = data.get('trash', '?')
        
        emoji = "✅" if status == "SUCCESS" else "❌" if status == "FAIL" else "⏱️"
        print(f"{emoji} {num_q:2d} preguntas → {status:8s} | Charts: {charts:3} | Size: {size} MB | Trash: {trash}")
    
    # Determinar límite
    print("\n" + "="*70)
    last_success = None
    for num_q in sorted(results.keys()):
        if results[num_q].get('result') == 'SUCCESS':
            last_success = num_q
        else:
            break
    
    if last_success:
        print(f"✓ LÍMITE DETECTADO: {last_success} PREGUNTAS")
        print(f"  (Aprox. {results[last_success].get('charts', '?')} gráficos)")
    else:
        print("✗ NO SE PUDO DETERMINAR LÍMITE")
    
    print("="*70)
    
    # Guardar
    with open('LIMITE_DETALLADO.txt', 'w') as f:
        f.write("ANÁLISIS DETALLADO DE LÍMITE DE SLICERS\n")
        f.write("="*70 + "\n\n")
        for num_q, data in results.items():
            f.write(f"{num_q} preguntas: {data}\n")
        if last_success:
            f.write(f"\nLÍMITE MÁXIMO: {last_success} preguntas\n")


if __name__ == "__main__":
    run_manual_tests()
