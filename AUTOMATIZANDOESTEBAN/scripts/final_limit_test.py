"""
Test final exhaustivo: 25, 26, 27 + análisis de correlación
"""
import os
import sys
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from test_limit_controlled import test_single_case
import time

print("\n" + "="*70)
print("TEST FINAL EXHAUSTIVO: 25, 26, 27 PREGUNTAS")
print("="*70)

test_cases = [25, 26, 27]
results = {}

for num_q in test_cases:
    result = test_single_case(num_q, timeout_seconds=60)
    if result:
        results[num_q] = result
    time.sleep(3)

# Compilar todos los resultados (incluyendo anteriores)
all_results = {
    5: {'charts': 12, 'trash': 0, 'size_mb': 0.06, 'result': 'SUCCESS'},
    10: {'charts': 17, 'trash': 0, 'size_mb': 0.07, 'result': 'SUCCESS'},
    12: {'charts': 19, 'trash': 0, 'size_mb': 0.07, 'result': 'SUCCESS'},
    14: {'charts': 21, 'trash': 0, 'size_mb': 0.08, 'result': 'SUCCESS'},
    16: {'charts': 23, 'trash': 0, 'size_mb': 0.08, 'result': 'SUCCESS'},
    18: {'charts': 25, 'trash': 0, 'result': 'SUCCESS'},
    20: {'charts': 27, 'trash': 0, 'result': 'SUCCESS'},
    22: {'charts': 29, 'trash': 0, 'result': 'SUCCESS'},
    24: {'charts': 31, 'trash': 0, 'result': 'SUCCESS'},
}
all_results.update(results)

# Resumen completo
print("\n" + "="*70)
print("RESUMEN COMPLETO DE TODOS LOS TESTS")
print("="*70)
print(f"{'Preguntas':<10} {'Gráficos':<10} {'Trash':<8} {'Size(MB)':<10} {'Resultado'}")
print("-"*70)

for num_q in sorted(all_results.keys()):
    data = all_results[num_q]
    status = data.get('result', 'UNKNOWN')
    charts = data.get('charts', '?')
    trash = data.get('trash', '?')
    size = data.get('size_mb', '?')
    emoji = "✅" if status == "SUCCESS" else "❌" if status == "FAIL" else "⏱️"
    print(f"{num_q:<10} {charts:<10} {trash:<8} {size:<10} {emoji} {status}")

# Análisis de correlación
print("\n" + "="*70)
print("ANÁLISIS DE CORRELACIÓN")
print("="*70)

successes = [k for k, v in all_results.items() if v.get('result') == 'SUCCESS']
failures = [k for k, v in all_results.items() if v.get('result') in ('FAIL', 'TIMEOUT')]

if successes:
    max_success = max(successes)
    max_success_charts = all_results[max_success].get('charts', '?')
    max_success_trash = all_results[max_success].get('trash', 0)
    print(f"✓ Último éxito: {max_success} preguntas → {max_success_charts} gráficos, {max_success_trash} trash")

if failures:
    min_failure = min(failures)
    min_failure_charts = all_results[min_failure].get('charts', '?')
    min_failure_trash = all_results[min_failure].get('trash', 0)
    print(f"✗ Primer fallo: {min_failure} preguntas → {min_failure_charts} gráficos, {min_failure_trash} trash")

# Determinar factor limitante
print("\n" + "="*70)
print("FACTOR LIMITANTE IDENTIFICADO:")
print("="*70)

# Verificar si todos los tests tienen trash=0
all_trash_zero = all(v.get('trash', 0) == 0 for v in all_results.values() if v.get('result') == 'SUCCESS')

if all_trash_zero:
    print("🔍 OBSERVACIÓN: Todos los archivos exitosos tienen trash=0")
    print("   → El generador NO está creando [trash]/ en estos tests")
    print("   → El límite real puede estar afectado por presencia de [trash]/")
    print("")

if successes and failures:
    gap = min_failure - max_success
    print(f"📊 LÍMITE EXACTO: Entre {max_success} y {min_failure} preguntas")
    print(f"   → Diferencia: {gap} pregunta(s)")
    print(f"   → Gráficos: Entre {max_success_charts} y {min_failure_charts}")
    print("")
    print("⚠️  CONCLUSIÓN:")
    print(f"   - Límite seguro confirmado: {max_success} PREGUNTAS")
    print(f"   - Límite de gráficos: ~{max_success_charts} gráficos")
    if all_trash_zero:
        print("   - NOTA: Estos tests NO tienen [trash]/ — archivos reales pueden fallar antes")
elif successes:
    print(f"✓ Límite mínimo confirmado: {max(successes)} preguntas")
    print("  (No se encontró punto de fallo en el rango probado)")

# Guardar resultado final
with open('ANALISIS_FINAL_LIMITE.txt', 'w', encoding='utf-8') as f:
    f.write("ANÁLISIS FINAL DE LÍMITE DE SLICERS\n")
    f.write("="*70 + "\n\n")
    f.write("RESUMEN DE TESTS:\n")
    for num_q in sorted(all_results.keys()):
        data = all_results[num_q]
        f.write(f"  {num_q} preguntas: {data}\n")
    f.write("\n")
    if successes and failures:
        f.write(f"LÍMITE EXACTO: Entre {max_success} y {min_failure} preguntas\n")
        f.write(f"LÍMITE SEGURO: {max_success} preguntas (~{max_success_charts} gráficos)\n")
    elif successes:
        f.write(f"LÍMITE MÍNIMO: {max(successes)} preguntas\n")
    if all_trash_zero:
        f.write("\nADVERTENCIA: Tests no generaron [trash]/ — límite real puede ser menor\n")

print("\n✓ Resultado guardado en: ANALISIS_FINAL_LIMITE.txt")
