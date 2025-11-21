"""
ANÁLISIS PROFUNDO DEL PROBLEMA - Diagnóstico completo
"""
import pandas as pd
import os
import sys

print("="*80)
print("DIAGNOSTICO COMPLETO DEL SISTEMA")
print("="*80)

# 1. Identificar el archivo de referencia CORRECTO
print("\n1. ARCHIVOS DE REFERENCIA OFE:")
archivos_informe = [f for f in os.listdir('.') if 'OFE' in f and f.endswith('.xlsx')]
for arch in archivos_informe:
    size = os.path.getsize(arch) / 1024
    print(f"   {arch}: {size:.1f} KB")

# 2. Analizar qué oficinas tienen informes que SÍ funcionan
print("\n2. GENERADORES QUE EXISTEN:")
generadores = {}
for f in os.listdir('Script de los formatos'):
    if f.startswith('Generararchivoexcel_') and f.endswith('.py') and f != 'Generararchivoexcel_prueba.py':
        nombre = f.replace('Generararchivoexcel_', '').replace('.py', '')
        size = os.path.getsize(f'Script de los formatos/{f}')
        generadores[nombre] = size

# Ordenar por tamaño (los más grandes probablemente tienen más lógica)
generadores_ordenados = sorted(generadores.items(), key=lambda x: x[1], reverse=True)
print("\n   Top 10 generadores (por tamaño):")
for i, (nombre, size) in enumerate(generadores_ordenados[:10], 1):
    print(f"   {i:2d}. {nombre:40s} - {size:6d} bytes")

# 3. Verificar si existe un dataset de prueba para otra oficina
print("\n3. DATASETS DE PRUEBA DISPONIBLES:")
datasets = [f for f in os.listdir('.') if f.endswith('.xlsx') and 'Calidad' in f]
for ds in datasets:
    try:
        df = pd.read_excel(ds, nrows=1)
        print(f"   {ds}: {len(df.columns)} columnas")
    except:
        print(f"   {ds}: [ERROR AL LEER]")

# 4. Comparar estructura del archivo problemático vs referencia
print("\n4. COMPARACION DE ARCHIVOS GENERADOS:")
archivos_test = [f for f in os.listdir('.') if 'TEST_OFE' in f and f.endswith('.xlsx')]
for arch in sorted(archivos_test):
    try:
        # Intentar leer con pandas
        xls = pd.ExcelFile(arch)
        hojas = xls.sheet_names
        print(f"\n   {arch}:")
        print(f"      Hojas: {hojas}")
        
        # Leer hoja T+G
        if 'T+G' in hojas:
            df_tg = pd.read_excel(xls, 'T+G', header=None, nrows=30)
            # Buscar celda con "ISC"
            isc_encontrado = False
            for i in range(30):
                for j in range(min(10, len(df_tg.columns))):
                    val = df_tg.iloc[i, j]
                    if pd.notna(val) and 'ISC' in str(val):
                        print(f"      ISC en fila {i+1}, col {j+1}: {str(val)[:40]}")
                        isc_encontrado = True
                        break
                if isc_encontrado:
                    break
            
            if not isc_encontrado:
                print(f"      [PROBLEMA] No se encontró 'ISC' en T+G")
    except Exception as e:
        print(f"   {arch}: [ERROR] {str(e)[:60]}")

# 5. Revisar si el generador de prueba tiene el bug
print("\n5. INSPECCION DEL GENERADOR PRUEBA:")
prueba_path = 'Script de los formatos/Generararchivoexcel_prueba.py'
with open(prueba_path, 'r', encoding='utf-8', errors='ignore') as f:
    contenido = f.read()
    
    # Buscar referencias circulares comunes
    if 'SUMPRODUCT' in contenido:
        print("   [OK] Usa SUMPRODUCT para cálculos")
    
    if 'IFERROR' in contenido:
        print("   [OK] Usa IFERROR para manejo de errores")
    
    # Contar fórmulas
    formulas = contenido.count('write_formula')
    print(f"   Total de fórmulas escritas: {formulas}")
    
    # Buscar si acepta parámetro de columnas
    if 'columnas_resaltar' in contenido:
        print("   [OK] Soporta columnas_resaltar")
    else:
        print("   [PROBLEMA] NO soporta columnas_resaltar")

print("\n" + "="*80)
print("FIN DEL DIAGNOSTICO")
print("="*80)
