try:
    import pandas as pd
    
    # Leer el informe generado para ver qué preguntas tiene
    archivo_informe = r'C:\Users\ecpereira\Desktop\AUTOMATIZANDOESTEBAN\Informe de Calidad OFE 202530.xlsx'
    
    print("Leyendo hoja Digitacion...")
    df = pd.read_excel(archivo_informe, sheet_name='Digitación')
    
    print(f"\nTotal columnas: {len(df.columns)}")
    print(f"Total filas: {len(df)}")
    
    print("\n=== COLUMNAS (nombres de preguntas) ===")
    for i, col in enumerate(df.columns, 1):
        print(f"{i}. {col}")
    
    print("\n=== PRIMERA FILA DE DATOS ===")
    print(df.iloc[0])
    
except Exception as e:
    print(f"Error: {e}")
    import traceback
    traceback.print_exc()
