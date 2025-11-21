"""
Test rápido para verificar que el código funciona
"""
print("=" * 80)
print("TEST: Importando slicer_injector...")
print("=" * 80)

try:
    from tools.slicer_injector import inject_slicers_into_existing_file
    print("✓ Import exitoso")
except Exception as e:
    print(f"✗ Error en import: {e}")
    import traceback
    traceback.print_exc()

print("\nTest completado")
