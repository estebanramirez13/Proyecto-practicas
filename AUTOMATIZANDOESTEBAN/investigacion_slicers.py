"""
Investigación: Cómo crear Slicers en Excel con Python

OPCIÓN 1: xlwings (Excel COM Automation)
========================================
Pros:
- Puede hacer TODO lo que Excel puede hacer
- API muy simple para slicers
- Control total sobre posicionamiento y estilo

Cons:
- Requiere Excel instalado en el servidor
- Más lento (abre Excel cada vez)

OPCIÓN 2: openpyxl con manipulación XML directa
===============================================
Pros:
- No requiere Excel instalado
- Más rápido

Cons:
- MUY complejo (manipular XML de slicers manualmente)
- Alta probabilidad de errores
- Difícil de mantener

OPCIÓN 3: xlsxwriter
===================
Resultado: NO SOPORTA SLICERS
xlsxwriter es write-only y no tiene API para slicers

DECISIÓN: xlwings es la única opción viable y confiable
"""

import xlwings as xw
import pandas as pd
import os

def crear_excel_con_slicers_xlwings(df, archivo_salida, columnas_slicer):
    """
    Crea un archivo Excel con una tabla y slicers usando xlwings
    
    Args:
        df: DataFrame con los datos
        archivo_salida: Ruta del archivo Excel a crear
        columnas_slicer: Lista de nombres de columnas para crear slicers
    """
    print(f"🔧 Creando Excel con slicers usando xlwings...")
    
    # Crear app de Excel (invisible)
    app = xw.App(visible=False)
    
    try:
        # Crear nuevo libro
        wb = app.books.add()
        ws = wb.sheets[0]
        ws.name = "T+G"
        
        # Escribir datos desde A28 (después del espacio para slicers)
        fila_inicio = 28
        ws.range(f'A{fila_inicio}').value = df
        
        # Crear tabla de Excel
        n_filas = len(df)
        n_cols = len(df.columns)
        
        # Rango de la tabla: desde A28 hasta última columna y fila
        ultima_col = chr(65 + n_cols - 1)  # A=65
        rango_tabla = f'A{fila_inicio}:{ultima_col}{fila_inicio + n_filas}'
        
        print(f"📊 Creando tabla en rango: {rango_tabla}")
        
        # Crear tabla usando API de Excel
        tabla = ws.api.ListObjects.Add(
            SourceType=1,  # xlSrcRange
            Source=ws.range(rango_tabla).api
        )
        tabla.Name = "TablaDatos"
        tabla.TableStyle = "TableStyleMedium2"
        
        # Crear slicers
        print(f"🎛️ Creando {len(columnas_slicer)} slicers...")
        
        # Cache de slicers
        slicers_cache = wb.api.SlicerCaches
        
        posicion_top = 10
        posicion_left = 50
        
        for i, columna in enumerate(columnas_slicer):
            if columna in df.columns:
                print(f"  - Slicer para: {columna}")
                
                # Crear slicer cache para esta columna
                slicer_cache = slicers_cache.Add2(
                    Source=tabla,
                    SourceField=columna,
                    Name=f"Slicer_{columna}"
                )
                
                # Agregar slicer a la hoja
                slicer = slicer_cache.Slicers.Add(
                    SlicerDestination=ws.api,
                    Name=f"Slicer_{columna}",
                    Caption=columna,
                    Top=posicion_top,
                    Left=posicion_left + (i * 250),  # Espaciado horizontal
                    Width=230,
                    Height=200
                )
                
                print(f"    ✓ Creado en posición: Top={posicion_top}, Left={posicion_left + (i * 250)}")
        
        # Guardar archivo
        if os.path.exists(archivo_salida):
            os.remove(archivo_salida)
        
        wb.save(archivo_salida)
        print(f"✅ Archivo guardado: {archivo_salida}")
        
        wb.close()
        
    except Exception as e:
        print(f"❌ Error: {e}")
        raise
    finally:
        app.quit()


# TEST RÁPIDO
if __name__ == "__main__":
    print("="*60)
    print("TEST: Crear Excel con Slicers usando xlwings")
    print("="*60)
    
    # Datos de prueba
    datos_prueba = {
        'Servicio': ['Matrícula', 'Matrícula', 'Becas', 'Becas', 'Préstamos', 'Préstamos'] * 5,
        'Financiación': ['Beca', 'Préstamo', 'Beca', 'Préstamo', 'Beca', 'Préstamo'] * 5,
        'Tipo': ['Estudiante', 'Egresado', 'Estudiante', 'Egresado', 'Estudiante', 'Egresado'] * 5,
        'Satisfacción': [5, 4, 3, 5, 4, 3] * 5,
        'Pregunta1': [5, 5, 4, 3, 4, 5] * 5,
        'Pregunta2': [4, 4, 3, 4, 5, 4] * 5
    }
    
    df_test = pd.DataFrame(datos_prueba)
    
    archivo_test = r"C:\Users\ecpereira\Desktop\AUTOMATIZANDOESTEBAN\test_slicers_xlwings.xlsx"
    
    columnas_para_slicers = ['Servicio', 'Financiación', 'Tipo']
    
    try:
        crear_excel_con_slicers_xlwings(
            df=df_test,
            archivo_salida=archivo_test,
            columnas_slicer=columnas_para_slicers
        )
        
        print("\n" + "="*60)
        print("✅ TEST EXITOSO")
        print("="*60)
        print(f"Archivo creado: {archivo_test}")
        print("Por favor, abre el archivo y verifica:")
        print("  1. Hay 3 slicers en la parte superior")
        print("  2. Los slicers están conectados a la tabla")
        print("  3. Al hacer clic en los slicers, la tabla se filtra")
        
    except Exception as e:
        print(f"\n❌ TEST FALLIDO: {e}")
        import traceback
        traceback.print_exc()
