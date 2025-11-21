"""
Refinar búsqueda: probar 18, 20, 22, 24 preguntas
"""
import os
import sys
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

# Importar función del script anterior
from test_limit_controlled import test_single_case
import time

print("\n" + "="*70)
print("REFINANDO BÚSQUEDA: 18-24 PREGUNTAS")
print("="*70)

test_cases = [18, 20, 22, 24]
results = {}

for num_q in test_cases:
    result = test_single_case(num_q, timeout_seconds=45)
    if result:
        results[num_q] = result
    time.sleep(3)

# Resumen
print("\n" + "="*70)
print("RESULTADOS REFINADOS")
print("="*70)

for num_q, data in results.items():
    status = data.get('result', 'UNKNOWN')
    charts = data.get('charts', '?')
    emoji = "✅" if status == "SUCCESS" else "❌" if status == "FAIL" else "⏱️"
    print(f"{emoji} {num_q} preguntas → {status} | Charts: {charts}")

# Determinar límite exacto
last_success = 16  # Ya sabemos que 16 funciona
for num_q in sorted(results.keys()):
    if results[num_q].get('result') == 'SUCCESS':
        last_success = num_q
    else:
        break

print("\n" + "="*70)
print(f"✓ LÍMITE EXACTO: {last_success} PREGUNTAS")
print("="*70)

# Guardar
with open('LIMITE_EXACTO.txt', 'w') as f:
    f.write(f"LÍMITE MÁXIMO DE PREGUNTAS CON SLICERS: {last_success}\n")
    f.write(f"Gráficos aprox: ~{results.get(last_success, {}).get('charts', '?')}\n")
