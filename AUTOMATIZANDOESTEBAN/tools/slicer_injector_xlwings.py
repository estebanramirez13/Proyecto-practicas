"""
Inyección de slicers usando xlwings (alternativa a VBS/COM)
Más robusto para archivos complejos
"""
import logging
import os

logger = logging.getLogger(__name__)


def inject_slicers_xlwings(
    file_path: str,
    slicer_columns: list,
    table_name: str = "TB",
    target_sheet: str = "T+G"
) -> tuple[bool, str]:
    """
    Agrega slicers usando xlwings (más robusto que VBS).
    
    Args:
        file_path: Ruta al archivo .xlsx
        slicer_columns: Lista de columnas para crear slicers
        table_name: Nombre de la tabla Excel
        target_sheet: Hoja donde colocar slicers
    
    Returns:
        (success: bool, message: str)
    """
    try:
        import xlwings as xw
        
        logger.info(f"[XLWINGS SLICER] Abriendo archivo: {file_path}")
        
        # Abrir Excel con xlwings (invisible)
        app = xw.App(visible=False, add_book=False)
        app.display_alerts = False
        app.screen_updating = False
        
        try:
            wb = app.books.open(file_path)
            
            # Buscar o crear la tabla
            table_found = False
            table_sheet = None
            list_obj = None
            
            for sheet in wb.sheets:
                try:
                    # Intentar acceder a la tabla por nombre
                    list_obj = sheet.api.ListObjects(table_name)
                    if list_obj:
                        table_sheet = sheet
                        table_found = True
                        break
                except:
                    continue
            
            # Si no existe, buscar hoja con datos y crear tabla
            if not table_found:
                logger.info(f"[XLWINGS SLICER] Tabla '{table_name}' no encontrada, buscando datos para crearla...")
                
                # Priorizar hojas específicas primero
                sheet_priority = [target_sheet, 'Digitación', 'datos_para_grafica', 'Data', 'Datos']
                all_sheets = [s for s in sheet_priority if s in [sh.name for sh in wb.sheets]]
                all_sheets += [sh.name for sh in wb.sheets if sh.name not in all_sheets]
                
                for sheet_name in all_sheets:
                    try:
                        sheet = wb.sheets[sheet_name]
                        # Buscar rango con datos (asumiendo encabezados en fila 1)
                        used_range = sheet.used_range
                        if used_range and used_range.rows.count > 1 and used_range.columns.count > 1:
                            # Crear tabla desde el rango usado
                            list_obj = sheet.api.ListObjects.Add(
                                SourceType=1,  # xlSrcRange
                                Source=used_range.api,
                                XlListObjectHasHeaders=1  # Tiene encabezados
                            )
                            list_obj.Name = table_name
                            table_sheet = sheet
                            table_found = True
                            logger.info(f"[XLWINGS SLICER] Tabla '{table_name}' creada en hoja '{sheet.name}' (rango: {used_range.address})")
                            break
                    except Exception as e:
                        logger.debug(f"[XLWINGS SLICER] No se pudo crear tabla en '{sheet_name}': {e}")
                        continue
            
            if not table_found:
                wb.close()
                app.quit()
                return False, f"No se pudo encontrar ni crear tabla '{table_name}'"
            
            logger.info(f"[XLWINGS SLICER] Tabla encontrada en hoja '{table_sheet.name}'")
            
            # Colocar slicers en la MISMA hoja que la tabla (para que funcionen correctamente)
            slicer_sheet = table_sheet
            logger.info(f"[XLWINGS SLICER] Slicers se agregarán en hoja '{slicer_sheet.name}' (donde está la tabla)")
            
            # Crear slicers
            slicers_added = []
            top_position = 20
            
            for col in slicer_columns:
                try:
                    # Crear SlicerCache
                    slicer_cache = wb.api.SlicerCaches.Add(table_sheet.api.ListObjects(table_name), col)
                    
                    # Crear Slicer en la hoja destino
                    slicer = slicer_cache.Slicers.Add(
                        slicer_sheet.api,
                        Name=f"Slicer_{col}",
                        Caption=col,
                        Top=top_position,
                        Left=1400,
                        Width=200,
                        Height=180
                    )
                    
                    slicers_added.append(col)
                    top_position += 195
                    logger.info(f"[XLWINGS SLICER] Slicer agregado: {col}")
                    
                except Exception as e:
                    logger.warning(f"[XLWINGS SLICER] No se pudo agregar slicer para '{col}': {e}")
            
            # Guardar y cerrar
            wb.save()
            wb.close()
            app.quit()
            
            if slicers_added:
                return True, f"✅ Slicers agregados: {', '.join(slicers_added)}"
            else:
                return False, "No se pudo agregar ningún slicer"
                
        except Exception as e:
            try:
                wb.close()
            except:
                pass
            app.quit()
            raise e
            
    except ImportError:
        logger.error("[XLWINGS SLICER] xlwings no está instalado")
        return False, "xlwings no está instalado (pip install xlwings)"
    except Exception as e:
        logger.error(f"[XLWINGS SLICER] Error: {e}")
        return False, f"Error: {str(e)}"
