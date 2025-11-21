"""Prueba del generador OFE con opciones de filtros"""
import sys
sys.path.append('Script de los formatos')
import Generararchivoexcel_OFE as gen_ofe
import pandas as pd

# Cargar dataset
df = pd.read_excel('Calidad_OFE_02102025.xlsx')
print(f"Dataset: {df.shape[0]} filas x {df.shape[1]} columnas\n")

# Parámetros
nombre = "TEST_OFE_SIN_FILTROS"
poblacion = 11321
preguntas = []  # Detectar automáticamente
comentarios = []
general = "General"
oficina = "OFE"
proceso = "Servicio OFE"
periodo = "202530"
tipos_grafica = {}  # Diccionario vacío

print("=" * 80)
print("TEST 1: Generando informe SIN filtros dinámicos")
print("=" * 80)

gen_ofe.excel_exportar(
    df, nombre, poblacion, preguntas, comentarios,
    general, oficina, proceso, periodo, tipos_grafica,
    habilitar_filtros=False  # SIN filtros
)

print("\n" + "=" * 80)
print("TEST 2: Generando informe CON filtros dinámicos")
print("=" * 80)

nombre2 = "TEST_OFE_CON_FILTROS"
gen_ofe.excel_exportar(
    df, nombre2, poblacion, preguntas, comentarios,
    general, oficina, proceso, periodo, tipos_grafica,
    habilitar_filtros=True  # CON filtros
)

print("\n✅ TESTS COMPLETADOS")
print(f"   Archivos generados:")
print(f"   1. {nombre}.xlsx (sin filtros)")
print(f"   2. {nombre2}.xlsx (con filtros - columnas amarillas)")
