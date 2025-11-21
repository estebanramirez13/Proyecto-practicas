"""
Test del flujo completo: genera informe normal + inyecta slicers
Simula exactamente lo que hace la app.
"""
import pandas as pd
import sys
from pathlib import Path
import os

# Agregar path del proyecto
sys.path.insert(0, str(Path(__file__).parent.parent))

# Simular generación de informe (usa tu función real aquí)
def generar_informe_sin_filtros(df, output_path):
    """
    USA EL ADAPTER para llamar al script real correctamente
    """
    import sys
    from pathlib import Path

    # Agregar paths
    sys.path.insert(0, str(Path(__file__).parent.parent))

    from tools.generator_adapter import wrap_legacy_generator
    from tools.generator_contract import ExportParams

    # Usar script OFE como ejemplo
    script_path = os.path.join(str(Path(__file__).parent.parent), "Script de los formatos", "Generararchivoexcel_OFE.py")

    # Crear adapter
    adapter = wrap_legacy_generator(script_path, func_name='excel_exportar')

    if adapter:
        # Crear parámetros
        params = ExportParams(
            df=df,
            nombre_archivo=output_path.replace('.xlsx', ''),
            numerodepoblacion=len(df),
            preguntas=['Pregunta1', 'Pregunta2'],
            comentarios=[],
            general=None,
            oficina='TEST',
            proceso='TEST',
            periodo_unico='2024-Q1',
            tipos_grafica=['barras']
        )

        # Ejecutar
        adapter(params)
        print(f"✓ Informe generado con script real via adapter: {output_path}")
    else:
        print("❌ No se pudo crear adapter")


# ===== TEST =====

# 1. Crear datos de prueba
df = pd.DataFrame({
    'Oficina': ['Barranquilla', 'Bogotá'] * 25,
    'Departamento': ['Ventas', 'Marketing', 'TI', 'RRHH'] * 12 + ['Ventas', 'Marketing'],
    'Pregunta1': [4, 5, 3, 4, 5] * 10,
    'Pregunta2': [3, 4, 5, 4, 3] * 10
})

print("=== TEST FLUJO COMPLETO ===\n")
print(f"Datos: {len(df)} filas\n")

# 2. Generar informe SIN filtros (flujo actual)
output_file = "TEST_FLUJO_COMPLETO.xlsx"
generar_informe_sin_filtros(df, output_file)

# 3. Inyectar slicers (nuevo paso)
from tools.slicer_injector import inject_slicers_into_existing_file

print("\n📊 Inyectando slicers...")

success, message = inject_slicers_into_existing_file(
    file_path=output_file,
    slicer_columns=['Oficina', 'Departamento'],
    table_name="TB",
    target_sheet="T+G"
)

print(f"\n✓ SUCCESS: {success}")
print(f"✓ MESSAGE: {message}")

print("\n=== VERIFICACIÓN MANUAL ===")
print(f"1. Abre {output_file} en Excel")
print("2. Hoja 'Digitación': tabla TB con datos")
print("3. Hoja 'T+G': fórmulas + slicers en la derecha")
print("4. Usa slicer 'Oficina' para filtrar a 'Barranquilla'")
print("5. VERIFICA: el 'Promedio Pregunta1' cambia")
print("\n✓ Si cambia = ÉXITO TOTAL")
