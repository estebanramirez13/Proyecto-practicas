"""
TEST COMPLETO: Generar informe OFE con slicers
"""
import pandas as pd
import sys
import os

# Agregar path del script
sys.path.append(r'C:\Users\ecpereira\Desktop\AUTOMATIZANDOESTEBAN\Script de los formatos')

from Generararchivoexcel_OFE import excel_exportar

print("="*70)
print("TEST: Generación de informe OFE con slicers")
print("="*70)

# Datos de prueba realistas para OFE
datos_prueba = {
    'Servicio': ['Matrícula 202530', 'Matrícula 202530', 'Becas y Financiación', 'Becas y Financiación', 'Préstamos ICETEX'] * 20,
    'Financiación': ['Beca Total', 'Préstamo ICETEX', 'Beca Total', 'Pago Contado', 'Préstamo ICETEX'] * 20,
    'Tipo de encuestado': ['Estudiante', 'Egresado', 'Estudiante', 'Estudiante', 'Egresado'] * 20,
    'Satisfacción General': [5, 4, 3, 5, 4] * 20,
    'Pregunta 1 - Claridad en la información': [5, 5, 4, 3, 4] * 20,
    'Pregunta 2 - Amabilidad del personal': [4, 4, 3, 4, 5] * 20,
    'Pregunta 3 - Tiempo de respuesta': [3, 5, 5, 3, 4] * 20,
    'Pregunta 4 - Calidad del servicio': [5, 4, 4, 5, 5] * 20,
    'Comentarios': ['Excelente servicio', 'Muy lento', 'Bien', 'Perfecto', 'Mejorar tiempos'] * 20
}

df_test = pd.DataFrame(datos_prueba)

print(f"📊 Datos de prueba: {len(df_test)} filas × {len(df_test.columns)} columnas")
print(f"   Columnas: {list(df_test.columns)}")

# Parámetros para la función
nombre_archivo = r"C:\Users\ecpereira\Desktop\AUTOMATIZANDOESTEBAN\TEST_OFE_CON_SLICERS"
numerodepoblacion = 500
Preguntas = ['Pregunta 1 - Claridad en la información', 
             'Pregunta 2 - Amabilidad del personal', 
             'Pregunta 3 - Tiempo de respuesta',
             'Pregunta 4 - Calidad del servicio']
columnas_observaciones = ['Comentarios']
general = 'Satisfacción General'
oficina = 'Oficina de Financiamiento Estudiantil'
proceso = 'Satisfacción en proceso de Matrícula 202530'
periodo = '202530'
tipos_grafica = None

print("\n🚀 Ejecutando generación de informe...")
print("-"*70)

try:
    excel_exportar(
        data=df_test,
        nombre_archivo=nombre_archivo,
        numerodepoblacion=numerodepoblacion,
        Preguntas=Preguntas,
        columnas_observaciones=columnas_observaciones,
        general=general,
        oficina=oficina,
        proceso=proceso,
        perido=periodo,
        tipos_grafica=tipos_grafica
    )
    
    print("\n" + "="*70)
    print("✅ TEST EXITOSO")
    print("="*70)
    print(f"Archivo generado: {nombre_archivo}.xlsx")
    print("\nPor favor, abre el archivo y verifica:")
    print("  1. ✅ Hoja 'Digitación' con los datos")
    print("  2. ✅ Hoja 'T+G' con slicers interactivos")
    print("  3. ✅ 3 slicers: Servicio, Financiación, Tipo de encuestado")
    print("  4. ✅ Tabla de datos en T+G desde fila 28")
    print("  5. ✅ Al hacer clic en slicers, la tabla se filtra")
    print("  6. ✅ Hoja 'Metodología' completa")
    print("  7. ✅ Hoja 'Comentarios u observaciones 1'")

except Exception as e:
    print("\n" + "="*70)
    print("❌ TEST FALLIDO")
    print("="*70)
    print(f"Error: {e}")
    import traceback
    traceback.print_exc()
