"""
TEST PROFESIONAL: Generador OFE con base robusta (Financiamiento_Empresarial)
"""
import pandas as pd
import sys
import os

sys.path.append('Script de los formatos')
import Generararchivoexcel_OFE as gen_ofe

print("="*80)
print("🏢 TEST GENERADOR OFE PROFESIONAL")
print("="*80)

# Cargar dataset REAL
df = pd.read_excel('Calidad_OFE_02102025.xlsx')
print(f"\n📊 Dataset: {df.shape[0]} filas x {df.shape[1]} columnas")

# Parámetros
nombre = "INFORME_OFE_PROFESIONAL"
poblacion = 11321
preguntas = []  # Detectar automáticamente
comentarios = []
general = next((c for c in df.columns if "general" in c.lower()), "")
oficina = "OFE"
proceso = "Servicio OFE"
periodo = "202530"
tipos_grafica = {}

print(f"📋 Pregunta general: '{general}'")
print(f"📅 Período: {periodo}")

print("\n" + "="*80)
print("⚙️  GENERANDO INFORME CON FILTROS DINÁMICOS...")
print("="*80)

try:
    gen_ofe.excel_exportar(
        df, nombre, poblacion, preguntas, comentarios,
        general, oficina, proceso, periodo, tipos_grafica,
        habilitar_filtros=True  # ← Activar filtros
    )
    
    print("\n" + "="*80)
    print("✅ GENERACIÓN EXITOSA")
    print("="*80)
    print(f"\n📄 Archivo: {os.path.abspath(nombre + '.xlsx')}")
    print("\n💡 INSTRUCCIONES:")
    print("   1. Abrir el archivo en Excel")
    print("   2. Las columnas amarillas son ideales para filtros")
    print("   3. Usar Datos > Filtro para segmentar")
    
except Exception as e:
    print("\n" + "="*80)
    print("❌ ERROR EN GENERACIÓN")
    print("="*80)
    print(f"\n{e}")
    import traceback
    traceback.print_exc()
