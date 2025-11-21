import pandas as pd

df = pd.read_excel(r'C:\Users\ecpereira\Desktop\AUTOMATIZANDOESTEBAN\ENCUESTAS_AGOSTO_FORMATO_CORRECTO.xlsx')

print('=' * 80)
print('COLUMNAS DEL ARCHIVO CONVERTIDO:')
print('=' * 80)
for i, col in enumerate(df.columns, 1):
    print(f'{i}. {col}')

print(f'\nTotal de registros: {len(df)}')
print(f'Total de columnas: {len(df.columns)}')

print('\n' + '=' * 80)
print('VALORES ÚNICOS EN COMPAÑÍA (para segmentar):')
print('=' * 80)
for comp in df['COMPAÑÍA'].unique():
    count = len(df[df['COMPAÑÍA'] == comp])
    print(f'  - {comp}: {count} registros')

print('\n' + '=' * 80)
print('PRIMERAS 3 FILAS:')
print('=' * 80)
print(df.head(3).to_string())
