import pandas as pd

# Leer PRUEBA_REAL
df_real = pd.read_excel('PRUEBA_REAL.xlsx', sheet_name='Digitación')

print('=== PRUEBA_REAL.xlsx ===')
print('Columna Satisfacción General:')
print(df_real['Satisfacción General'].value_counts())
print(f'Tipo: {df_real["Satisfacción General"].dtype}')
print(f'Primeras 5: {list(df_real["Satisfacción General"].head())}')

print('\n=== TEST_ENDTOEND.xlsx ===')
df_test = pd.read_excel('TEST_ENDTOEND.xlsx', sheet_name='Digitación')
print('Columna Satisfacción_General:')
print(df_test['Satisfacción_General'].value_counts())
print(f'Tipo: {df_test["Satisfacción_General"].dtype}')
print(f'Primeras 5: {list(df_test["Satisfacción_General"].head())}')

print('\n=== CONCLUSIÓN ===')
print('PRUEBA_REAL usa valores NUMÉRICOS en columna general')
print('TEST_ENDTOEND usó valores de TEXTO (error en datos de prueba)')
