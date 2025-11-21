import pandas as pd

df = pd.read_excel('TEST_ENDTOEND.xlsx', sheet_name='Digitación')

print('Valores únicos en Satisfacción_General:')
print(df['Satisfacción_General'].value_counts())
print(f'\nTipo de datos: {df["Satisfacción_General"].dtype}')
print(f'\nPrimeras 10 valores:')
print(df['Satisfacción_General'].head(10))
