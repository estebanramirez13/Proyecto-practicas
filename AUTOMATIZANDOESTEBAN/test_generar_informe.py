import pandas as pd
from helpers.reporte_oficina_nueva_slicers import generar_reporte_oficina_nueva_con_slicers

# Cargar dataset de prueba
ruta_dataset = 'AUTOMATIZANDOESTEBAN/DATASET_PRUEBA_PEQUEÑO.csv'
df = pd.read_csv(ruta_dataset)
print('Columnas leídas:', list(df.columns))

# Parámetros de ejemplo
plantilla_path = 'PRUEBA_REAL.xlsx'
output_path = 'INFORME_GENERADO_PRUEBA.xlsx'
campos_slicer = ['Oficina', 'Departamento']
preguntas_seleccionadas = ['Pregunta1', 'Pregunta2', 'Pregunta3']
campo_valor = 'Satisfacción General'

# Generar informe
resultado = generar_reporte_oficina_nueva_con_slicers(
    df,
    plantilla_path,
    output_path,
    campos_slicer,
    preguntas_seleccionadas,
    campo_valor
)
print(resultado)
