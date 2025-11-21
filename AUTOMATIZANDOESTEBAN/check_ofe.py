import pandas as pd
import sys

archivo = r'C:\Users\ecpereira\Desktop\AUTOMATIZANDOESTEBAN\Calidad_OFE_02102025.xlsx'

try:
    # Leer archivo
    df = pd.read_excel(archivo)
    
    print("=" * 80)
    print("ARCHIVO: Calidad_OFE_02102025.xlsx")
    print("=" * 80)
    print(f"\nDimensiones: {df.shape[0]} filas x {df.shape[1]} columnas")
    
    print("\n" + "=" * 80)
    print("COLUMNAS:")
    print("=" * 80)
    for i, col in enumerate(df.columns, 1):
        print(f"{i:2d}. {col}")
    
    print("\n" + "=" * 80)
    print("PRIMERAS 2 FILAS:")
    print("=" * 80)
    pd.set_option('display.max_columns', None)
    pd.set_option('display.width', None)
    print(df.head(2))
    
    print("\n" + "=" * 80)
    print("FORMATO:")
    print("=" * 80)
    # Verificar si es ancho o largo
    if 'Pregunta' in df.columns or 'pregunta' in str(df.columns).lower():
        print("⚠️  FORMATO LARGO detectado (necesita conversión)")
    else:
        print("✅ FORMATO ANCHO (listo para procesar)")
    
except Exception as e:
    print(f"ERROR: {e}", file=sys.stderr)
    import traceback
    traceback.print_exc()
    sys.exit(1)
