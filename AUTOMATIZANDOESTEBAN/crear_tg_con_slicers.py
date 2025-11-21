"""
Módulo para crear hoja T+G con slicers reales usando xlwings
Compatible con el sistema de generación de informes OFE

Uso:
    from crear_tg_con_slicers import crear_hoja_tg_con_slicers
    
    crear_hoja_tg_con_slicers(
        workbook_path="informe.xlsx",
        df_datos=df,
        columnas_slicer=["Servicio", "Financiación", "Tipo de encuestado"]
    )
"""

import xlwings as xw
import pandas as pd
import os
from datetime import datetime


def crear_hoja_tg_con_slicers(workbook_path, df_datos, columnas_slicer=None, nombre_hoja="T+G"):
    """
    Crea o actualiza la hoja T+G en un workbook existente con tabla y slicers
    
    Args:
        workbook_path (str): Ruta del archivo Excel (puede existir o no)
        df_datos (pd.DataFrame): DataFrame con los datos a mostrar
        columnas_slicer (list): Lista de nombres de columnas para crear slicers.
                               Si es None, se usan las primeras 3 columnas categóricas
        nombre_hoja (str): Nombre de la hoja a crear/actualizar (default: "T+G")
    
    Returns:
        bool: True si se creó exitosamente, False si hubo error
    """
    
    if df_datos is None or df_datos.empty:
        print("⚠️ DataFrame vacío, no se puede crear T+G")
        return False
    
    # Auto-detectar columnas para slicers si no se especifican
    if columnas_slicer is None:
        # Buscar columnas categóricas (object o con pocos valores únicos)
        candidatas = []
        for col in df_datos.columns:
            if df_datos[col].dtype == 'object' or df_datos[col].nunique() < 20:
                candidatas.append(col)
        columnas_slicer = candidatas[:3]  # Máximo 3 slicers
    
    # Filtrar solo columnas que existen en el DataFrame
    columnas_slicer = [c for c in columnas_slicer if c in df_datos.columns]
    
    print(f"🔧 Creando hoja '{nombre_hoja}' con slicers usando xlwings...")
    print(f"   Datos: {len(df_datos)} filas × {len(df_datos.columns)} columnas")
    print(f"   Slicers: {columnas_slicer}")
    
    # Determinar si el archivo ya existe
    archivo_existe = os.path.exists(workbook_path)
    
    # Crear app de Excel (invisible)
    app = xw.App(visible=False)
    
    try:
        # Abrir workbook existente o crear nuevo
        if archivo_existe:
            wb = app.books.open(workbook_path)
            print(f"   📂 Archivo existente abierto")
        else:
            wb = app.books.add()
            print(f"   📄 Nuevo archivo creado")
        
        # Eliminar hoja si ya existe
        if nombre_hoja in [s.name for s in wb.sheets]:
            wb.sheets[nombre_hoja].delete()
            print(f"   🗑️ Hoja '{nombre_hoja}' existente eliminada")
        
        # Crear nueva hoja
        if archivo_existe:
            ws = wb.sheets.add(nombre_hoja, before=wb.sheets[0])
        else:
            ws = wb.sheets[0]
            ws.name = nombre_hoja
        
        # TÍTULO (fila 1)
        ws.range('B1').value = "EVALUACIÓN DE LA CALIDAD DE LOS SERVICIOS EN LA ADMINISTRACIÓN UNIVERSITARIA"
        ws.range('B1:V1').api.Merge()
        ws.range('B1').api.Font.Bold = True
        ws.range('B1').api.Font.Size = 14
        ws.range('B1').api.HorizontalAlignment = -4108  # xlCenter
        ws.range('B1').api.Interior.Color = 0xE7E6E6  # Gris claro
        
        # Escribir datos desde fila 28
        fila_inicio = 28
        ws.range(f'A{fila_inicio}').options(index=False).value = df_datos
        
        # Aplicar formato a encabezados de la tabla
        ultima_col_letra = chr(65 + len(df_datos.columns) - 1)
        rango_encabezados = f'A{fila_inicio}:{ultima_col_letra}{fila_inicio}'
        ws.range(rango_encabezados).api.Font.Bold = True
        ws.range(rango_encabezados).api.Interior.Color = 0xD9D9D9  # Gris
        
        # Crear tabla de Excel
        n_filas = len(df_datos)
        n_cols = len(df_datos.columns)
        
        ultima_col_letra = chr(65 + n_cols - 1)
        rango_tabla = f'A{fila_inicio}:{ultima_col_letra}{fila_inicio + n_filas}'
        
        print(f"   📊 Creando tabla en rango: {rango_tabla}")
        
        # Crear tabla usando API de Excel
        tabla = ws.api.ListObjects.Add(
            SourceType=1,  # xlSrcRange
            Source=ws.range(rango_tabla).api
        )
        tabla.Name = "TablaTyG"
        tabla.TableStyle = "TableStyleMedium2"
        
        # Crear slicers solo si hay columnas especificadas
        if columnas_slicer:
            print(f"   🎛️ Creando {len(columnas_slicer)} slicers...")
            
            # Cache de slicers
            slicers_cache = wb.api.SlicerCaches
            
            # Posicionamiento de slicers (filas 3-25 aprox)
            posicion_top = 40  # Píxeles desde arriba
            posicion_left = 50
            ancho_slicer = 230
            alto_slicer = 180
            espaciado_horizontal = 250
            
            for i, columna in enumerate(columnas_slicer):
                if columna in df_datos.columns:
                    try:
                        print(f"      - Slicer para: {columna}")
                        
                        # Crear slicer cache para esta columna
                        slicer_cache = slicers_cache.Add2(
                            Source=tabla,
                            SourceField=columna,
                            Name=f"Slicer_{columna.replace(' ', '_')}"
                        )
                        
                        # Agregar slicer a la hoja
                        slicer = slicer_cache.Slicers.Add(
                            SlicerDestination=ws.api,
                            Name=f"Slicer_{columna.replace(' ', '_')}",
                            Caption=columna,
                            Top=posicion_top,
                            Left=posicion_left + (i * espaciado_horizontal),
                            Width=ancho_slicer,
                            Height=alto_slicer
                        )
                        
                        print(f"        ✓ Creado en posición: Top={posicion_top}, Left={posicion_left + (i * espaciado_horizontal)}")
                    
                    except Exception as e:
                        print(f"        ⚠️ Error creando slicer para '{columna}': {e}")
        
        # Ajustar ancho de columnas
        ws.autofit()
        
        # Guardar archivo
        if os.path.exists(workbook_path) and not archivo_existe:
            os.remove(workbook_path)
        
        wb.save(workbook_path)
        print(f"   ✅ Archivo guardado: {workbook_path}")
        
        wb.close()
        return True
        
    except Exception as e:
        print(f"   ❌ Error creando T+G con slicers: {e}")
        import traceback
        traceback.print_exc()
        return False
        
    finally:
        app.quit()


def agregar_tg_a_workbook_existente(workbook_path, df_datos, columnas_slicer=None):
    """
    Wrapper para agregar T+G a un workbook ya existente
    (Útil para el flujo donde ya se creó el Excel con xlsxwriter)
    
    Args:
        workbook_path (str): Ruta del archivo Excel existente
        df_datos (pd.DataFrame): Datos para la tabla
        columnas_slicer (list): Columnas para slicers
    
    Returns:
        bool: True si exitoso
    """
    
    if not os.path.exists(workbook_path):
        print(f"⚠️ El archivo {workbook_path} no existe")
        return False
    
    # Verificar que el archivo no esté bloqueado
    import time
    max_intentos = 5
    for intento in range(max_intentos):
        try:
            # Intentar abrir el archivo para verificar que no esté bloqueado
            with open(workbook_path, 'r+b') as f:
                pass
            break
        except PermissionError:
            if intento < max_intentos - 1:
                print(f"   ⏳ Archivo bloqueado, esperando... ({intento+1}/{max_intentos})")
                time.sleep(0.5)
            else:
                print(f"   ❌ No se pudo acceder al archivo después de {max_intentos} intentos")
                return False
    
    return crear_hoja_tg_con_slicers(workbook_path, df_datos, columnas_slicer)


# TEST
if __name__ == "__main__":
    print("="*70)
    print("TEST: Crear T+G con slicers")
    print("="*70)
    
    # Datos de prueba más realistas
    datos = {
        'Servicio': ['Matrícula 202530', 'Matrícula 202530', 'Becas', 'Préstamos', 'Matrícula 202530'] * 10,
        'Financiación': ['Beca Total', 'Préstamo ICETEX', 'Beca Total', 'Préstamo ICETEX', 'Pago Contado'] * 10,
        'Tipo de encuestado': ['Estudiante', 'Egresado', 'Estudiante', 'Estudiante', 'Egresado'] * 10,
        'Satisfacción General': [5, 4, 3, 5, 4] * 10,
        'Pregunta 1': [5, 5, 4, 3, 4] * 10,
        'Pregunta 2': [4, 4, 3, 4, 5] * 10,
        'Pregunta 3': [3, 5, 5, 3, 4] * 10
    }
    
    df_test = pd.DataFrame(datos)
    
    archivo = r"C:\Users\ecpereira\Desktop\AUTOMATIZANDOESTEBAN\test_tg_completo.xlsx"
    
    exito = crear_hoja_tg_con_slicers(
        workbook_path=archivo,
        df_datos=df_test,
        columnas_slicer=['Servicio', 'Financiación', 'Tipo de encuestado'],
        nombre_hoja="T+G"
    )
    
    if exito:
        print("\n" + "="*70)
        print("✅ TEST EXITOSO - Abre el archivo y verifica los slicers")
        print("="*70)
    else:
        print("\n❌ TEST FALLIDO")
