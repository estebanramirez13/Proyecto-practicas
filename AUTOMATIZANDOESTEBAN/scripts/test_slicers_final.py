from excel_slicer_generator import generate_excel_with_slicers
import pandas as pd
from pathlib import Path

# DataFrame de prueba
df = pd.DataFrame({
    'Producto': ['Laptop HP', 'Mouse Logitech', 'Teclado Mecánico', 'Monitor LG', 'Webcam'],
    'Categoría': ['Computadoras', 'Accesorios', 'Accesorios', 'Monitores', 'Accesorios'],
    'Marca': ['HP', 'Logitech', 'Corsair', 'LG', 'Logitech'],
    'Ventas': [15000, 350, 1200, 4500, 800],
    'Stock': [25, 150, 45, 30, 80]
})

print("=== TEST DE SLICERS DIRECTOS (PYTHON) ===\n")

# Generar Excel con slicers
result = generate_excel_with_slicers(
    df=df,
    output_path='TEST_SLICERS_DIRECTO.xlsx',
    enable_slicers=True
)

print(f"✓ SUCCESS: {result.success}")
print(f"✓ METHOD: {result.method}")
print(f"✓ HAS_SLICERS: {result.has_slicers}")
print(f"✓ MESSAGE: {result.message}")
print(f"✓ FILE: {result.file_path}")

if result.success:
    print("\n¡ABRIR EL ARCHIVO EN EXCEL Y VERIFICAR SLICERS EN HOJA 'T+G'!")
