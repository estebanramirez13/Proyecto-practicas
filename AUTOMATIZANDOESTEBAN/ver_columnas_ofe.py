import pandas as pd

df = pd.read_excel('Calidad_OFE_02102025.xlsx')
print('Primeras 20 columnas del dataset real:')
print('='*80)
for i, col in enumerate(df.columns[:20], 1):
    print(f'{i}. {col}')
