"""
Script para encontrar el límite exacto de preguntas que soporta inyección de slicers
"""
import os
import sys
import pandas as pd
import numpy as np

# Agregar proyecto a path
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from tools.generator_contract import ExportParams
from tools.slicer_injector import inject_slicers_into_existing_file
import importlib.util


def test_questions_count(num_questions):
    """
    Genera informe con N preguntas e intenta inyectar slicers.
    Retorna True si funciona, False si falla.
    """
    print(f"\n{'='*60}")
    print(f"PROBANDO CON {num_questions} PREGUNTAS")
    print(f"{'='*60}")
    
    # Crear dataset de prueba
    np.random.seed(42)
    data = {
        'Oficina': np.random.choice(['Oficina A', 'Oficina B', 'Oficina C'], 100),
        'Departamento': np.random.choice(['Ventas', 'IT', 'RRHH'], 100),
        'Satisfacción General': np.random.choice(['1', '2', '3', '4', '5'], 100),
    }
    
    # Agregar N preguntas
    for i in range(1, num_questions + 1):
        data[f'Pregunta{i}'] = np.random.choice(['1', '2', '3', '4', '5', 'No Aplica'], 100)
    
    df = pd.DataFrame(data)
    
    # Nombre de archivo único
    output_file = f"TEST_LIMIT_{num_questions}Q.xlsx"
    
    try:
        # Cargar generador
        script_path = "Script de los formatos/Generararchivoexcel_prueba.py"
        spec = importlib.util.spec_from_file_location("gen", script_path)
        gen_module = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(gen_module)
        
        # Crear params
        question_cols = [f'Pregunta{i}' for i in range(1, num_questions + 1)]
        
        params = ExportParams(
            data=df,
            output_path=output_file,
            meta={
                'numerodepoblacion': 100,
                'preguntas': question_cols,
                'comentarios': [],
                'general': 'Satisfacción_General',
                'oficina': 'TEST',
                'proceso': 'LIMITE',
                'periodo': '2025',
                'tipos_grafica': {}
            },
            options={}
        )
        
        # Generar
        print(f"  → Generando informe...")
        gen_module.excel_exportar(params)
        
        if not os.path.exists(output_file):
            print(f"  ✗ Archivo no generado")
            return False
        
        # Esperar a que se libere
        import time
        time.sleep(3)
        
        # Contar gráficos
        import zipfile
        with zipfile.ZipFile(output_file) as z:
            charts = [n for n in z.namelist() if n.startswith('xl/charts/')]
            trash = [n for n in z.namelist() if n.startswith('[trash]/')]
            print(f"  → Gráficos: {len(charts)}, [trash]: {len(trash)}")
        
        # Intentar inyectar slicers
        print(f"  → Inyectando slicers...")
        success, message = inject_slicers_into_existing_file(
            output_file,
            ['Oficina', 'Departamento'],
            'TB',
            'T+G'
        )
        
        if success:
            print(f"  ✓ ÉXITO: Slicers inyectados")
            return True
        else:
            print(f"  ✗ FALLO: {message}")
            return False
            
    except Exception as e:
        print(f"  ✗ ERROR: {e}")
        return False
    finally:
        # Limpiar archivo de prueba
        if os.path.exists(output_file):
            try:
                os.remove(output_file)
            except:
                pass


def binary_search_limit():
    """
    Busca el límite usando búsqueda binaria
    """
    print("\n" + "="*60)
    print("BUSCANDO LÍMITE EXACTO DE PREGUNTAS PARA SLICERS")
    print("="*60)
    
    # Sabemos que 5 funciona y 28 falla
    low = 5
    high = 28
    last_working = 5
    
    while low <= high:
        mid = (low + high) // 2
        print(f"\nProbando punto medio: {mid} preguntas")
        
        if test_questions_count(mid):
            # Funciona, probar con más preguntas
            last_working = mid
            low = mid + 1
        else:
            # Falla, probar con menos preguntas
            high = mid - 1
    
    print("\n" + "="*60)
    print(f"RESULTADO: LÍMITE MÁXIMO = {last_working} PREGUNTAS")
    print("="*60)
    
    return last_working


if __name__ == "__main__":
    limit = binary_search_limit()
    
    # Guardar resultado
    with open('LIMITE_SLICERS.txt', 'w') as f:
        f.write(f"Límite máximo de preguntas con slicers: {limit}\n")
        f.write(f"Estimación de gráficos: ~{limit * 2}\n")
    
    print(f"\nResultado guardado en: LIMITE_SLICERS.txt")
