"""
Función profesional para agregar PivotTable + Slicers a un informe OFE existente
Usa xlwings para manipulación nativa de Excel (100% estable)
"""
import xlwings as xw
import os
import time


def sanitizar_nombre_slicer(nombre):
    # Elimina caracteres especiales, acorta longitud y quita espacios
    import re
    nombre = nombre.strip()
    nombre = re.sub(r'[^A-Za-z0-9_]', '_', nombre)
    if len(nombre) > 25:
        nombre = nombre[:25]
    return nombre

def agregar_pivot_dinamico(ruta_archivo, columnas_slicer, columna_valores='Satisfacción general'):
    """
    Agrega una tabla dinámica con slicers a un archivo Excel existente
    
    Args:
        ruta_archivo: Path completo al archivo Excel
        columnas_slicer: Lista de columnas para usar como slicers (ej: ['Servicio', 'Financiación'])
        columna_valores: Columna para agregar/contar en la pivot
    
    Returns:
        bool: True si se agregó exitosamente
    """
    
    if not os.path.exists(ruta_archivo):
        print(f"❌ Archivo no encontrado: {ruta_archivo}")
        return False
    
    if not columnas_slicer or len(columnas_slicer) == 0:
        print("⚠️ No hay columnas de segmentación - omitiendo bloque dinámico")
        return True
    
    print(f"\n🎯 Agregando bloque dinámico (PivotTable + {len(columnas_slicer)} slicers)...")
    
    try:
        app = xw.App(visible=False, add_book=False)
        app.display_alerts = False
        app.screen_updating = False
        
        try:
            # Abrir archivo con reintentos
            wb = None
            for intento in range(5):
                try:
                    wb = app.books.open(ruta_archivo, update_links=False, read_only=False)
                    break
                except Exception as e:
                    if intento < 4:
                        time.sleep(0.8)
                    else:
                        raise e
            
            if not wb:
                raise Exception("No se pudo abrir el archivo")
            
            # Obtener hojas
            ws_digitacion = wb.sheets['Digitación']
            ws_tg = wb.sheets['T+G']
            
            # Verificar que existe la tabla TB
            try:
                tabla = ws_digitacion.api.ListObjects('TB')
                print(f"   ✅ Tabla 'TB' encontrada ({tabla.Range.Rows.Count} filas)")
            except Exception:
                print("   ⚠️ Tabla 'TB' no encontrada - creándola...")
                # Crear tabla desde datos
                used_range = ws_digitacion.api.UsedRange
                tabla = ws_digitacion.api.ListObjects.Add(1, used_range, None, 1)
                tabla.Name = "TB"
                tabla.TableStyle = "TableStyleMedium2"
            
            # Obtener nombres de columnas de la tabla
            nombres_cols = [tabla.ListColumns(i).Name for i in range(1, tabla.ListColumns.Count + 1)]
            print(f"   ℹ️ Tabla tiene {len(nombres_cols)} columnas")
            
            # Validar que las columnas de slicer existen
            cols_validas = []
            for col in columnas_slicer[:3]:  # Máximo 3 slicers
                # Búsqueda exacta o case-insensitive
                if col in nombres_cols:
                    cols_validas.append(col)
                else:
                    # Buscar por coincidencia parcial o case-insensitive
                    for nc in nombres_cols:
                        if col.lower() in nc.lower() or nc.lower() in col.lower():
                            cols_validas.append(nc)
                            print(f"   ↪️ '{col[:30]}...' → '{nc[:30]}...'")
                            break
            
            if len(cols_validas) == 0:
                print("   ⚠️ No se encontraron columnas válidas para slicers")
                wb.close()
                return True
            
            print(f"   ✅ {len(cols_validas)} columnas válidas para slicers")
            
            # ============================================================
            # CREAR PIVOTTABLE
            # ============================================================
            

            # Definir ubicación de la PivotTable principal en T+G (A2)
            pivot_dest = ws_tg.range('A2')
            pivot_cache = wb.api.PivotCaches().Create(
                SourceType=1,
                SourceData=tabla.Range
            )
            pivot_table = pivot_cache.CreatePivotTable(
                TableDestination=pivot_dest.api,
                TableName="PivotTable_TG"
            )
            print("   ✅ PivotTable principal creada en T+G")
            # Agregar todos los campos relevantes como filas y filtros
            for idx, col in enumerate(cols_validas):
                try:
                    if idx == 0:
                        pivot_table.PivotFields(col).Orientation = 1  # xlRowField
                        pivot_table.PivotFields(col).Position = 1
                    else:
                        pivot_table.PivotFields(col).Orientation = 3  # xlPageField (Filtro)
                        print(f"   ✅ Campo de filtro agregado: {col}")
                except Exception as e:
                    print(f"   ⚠️ No se pudo agregar campo '{col}': {e}")
            # Agregar campo de valores
            try:
                if columna_valores in nombres_cols:
                    valor_field = pivot_table.PivotFields(columna_valores)
                else:
                    valor_field = pivot_table.PivotFields(nombres_cols[0])
                pivot_table.AddDataField(
                    valor_field,
                    "Cantidad",
                    -4112
                )
            except Exception as e:
                print(f"   ⚠️ No se pudo agregar campo de datos: {e}")
            try:
                pivot_table.TableStyle2 = "PivotStyleMedium9"
            except Exception:
                pass
            
            # ============================================================
            # CREAR SLICERS
            # ============================================================
            
            slicers_creados = 0
            left_start = pivot_dest.left
            top_start = pivot_dest.top
            ancho_slicer = 200
            alto_slicer = 150
            espaciado_v = 160
            
            for idx, col_name in enumerate(cols_validas[:3]):

                try:
                    # Sanitizar nombre de columna para slicer
                    nombre_col_slicer = sanitizar_nombre_slicer(col_name)
                    # Crear slicer cache
                    slicer_cache = wb.api.SlicerCaches.Add2(
                        pivot_table,
                        col_name,
                        nombre_col_slicer + "_Slicer"
                    )
                    # Crear slicer visual
                    nombre_slicer = f"Slicer_{idx+1}_" + nombre_col_slicer
                    slicer = slicer_cache.Slicers.Add(
                        ws_tg.api,
                        Name=nombre_slicer
                    )
                    # Posicionar
                    slicer.Top = top_start + (idx * espaciado_v)
                    slicer.Left = left_start + 300  # A la derecha de la pivot
                    slicer.Width = ancho_slicer
                    slicer.Height = alto_slicer
                    slicers_creados += 1
                    print(f"   ✅ Slicer {slicers_creados}: {col_name[:40]}...")
                except Exception as e:
                    print(f"   ⚠️ Error creando slicer '{col_name[:30]}...': {e}")
            
            if slicers_creados > 0:
                print(f"   🎉 {slicers_creados} slicers operativos")
            
            # Agregar título para el bloque dinámico
            try:
                titulo_cell = ws_tg.range('AA1')
                titulo_cell.value = "VISTA DINÁMICA CON FILTROS"
                titulo_cell.api.Font.Bold = True
                titulo_cell.api.Font.Size = 12
                titulo_cell.api.Font.Color = 0x0000FF
            except Exception:
                pass
            
            # Guardar
            wb.save()
            wb.close()
            print("   💾 Archivo guardado con bloque dinámico")
            
            return True
            
        finally:
            app.quit()
            
    except Exception as e:
        print(f"   ❌ Error agregando bloque dinámico: {e}")
        import traceback
        traceback.print_exc()
        return False


if __name__ == "__main__":
    # Test standalone
    print("🧪 Test de agregar_pivot_dinamico...")
    
    # Usar el archivo de prueba si existe
    archivo_test = r"C:\Users\ecpereira\Desktop\AUTOMATIZANDOESTEBAN\PRUEBA_OFE_REAL.xlsx"
    
    if os.path.exists(archivo_test):
        resultado = agregar_pivot_dinamico(
            ruta_archivo=archivo_test,
            columnas_slicer=[
                '¿A cuál de los siguientes servicios accediste en este semestre? - Asesoría alternativas de financiación',
                '¿A cuál de los siguientes servicios accediste en este semestre? - Legalización de alternativas de financiación (becas, créditos, auxilios, otros)'
            ],
            columna_valores='Satisfacción general'
        )
        
        if resultado:
            print("\n✅ Test exitoso - revisar archivo")
        else:
            print("\n❌ Test falló")
    else:
        print(f"❌ Archivo de prueba no encontrado: {archivo_test}")
