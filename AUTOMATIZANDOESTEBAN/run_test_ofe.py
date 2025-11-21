import pandas as pd
import importlib.util
import os

# Build DataFrame
n = 30
df = pd.DataFrame({
    'Servicio': ['A','B','C']*(n//3),
    'Financiación': ['Pública','Privada','Mixta']*(n//3),
    'Tipo de encuestado': ['Estudiante','Docente','Administrativo']*(n//3),
    'Satisfacción general': [5,4,3]* (n//3),
    'Pregunta 1': [5,4,3]* (n//3),
})

# Load generator by absolute path (space-safe)
base = os.path.abspath(os.path.dirname(__file__))
script_path = os.path.join(base, 'Script de los formatos', 'Generararchivoexcel_OFE.py')
spec = importlib.util.spec_from_file_location('gen', script_path)
mod = importlib.util.module_from_spec(spec)
spec.loader.exec_module(mod)

# Call export
mod.excel_exportar(
    data=df,
    nombre_archivo='PRUEBA_OFE_AGENT',
    numerodepoblacion=100,
    Preguntas=['Pregunta 1'],
    columnas_observaciones=[],
    general='Satisfacción general',
    oficina='OFE',
    proceso='Servicio OFE',
    perido='2025',
    tipos_grafica={}
)

print('OK: Archivo generado PRUEBA_OFE_AGENT.xlsx')
