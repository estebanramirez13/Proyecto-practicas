import pandas as pd

archivo = r'C:\Users\ecpereira\Desktop\AUTOMATIZANDOESTEBAN\Calidad_OFE_02102025.xlsx'

df = pd.read_excel(archivo)

print("=" * 80)
print("ESTRUCTURA DEL ARCHIVO DE DATOS OFE")
print("=" * 80)
print(f"\nShape: {df.shape} (filas x columnas)")
print(f"\nColumnas ({len(df.columns)}):")
for i, col in enumerate(df.columns, 1):
    print(f"  {i}. {col}")

print("\n" + "=" * 80)
print("PRIMERAS 3 FILAS:")
print("=" * 80)
print(df.head(3).to_string())

print("\n" + "=" * 80)
print("TIPOS DE DATOS:")
print("=" * 80)
print(df.dtypes)

print("\n" + "=" * 80)
print("VALORES ÚNICOS EN COLUMNAS CLAVE:")
print("=" * 80)

# Buscar columnas que parezcan de satisfacción
for col in df.columns:
    col_lower = col.lower()
    if any(x in col_lower for x in ['satisf', 'califica', 'servicio', 'atencion', 'general']):
        unicos = df[col].dropna().unique()
        print(f"\n{col}:")
        print(f"  Valores únicos: {unicos[:10]}")  # Primeros 10
        print(f"  Total únicos: {len(unicos)}")
