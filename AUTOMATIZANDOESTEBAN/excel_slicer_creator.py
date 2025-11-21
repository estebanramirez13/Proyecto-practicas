"""
Crea slicers en Excel usando xlwings directamente (sin VBA).
"""
import xlwings as xw
import logging

logger = logging.getLogger(__name__)


def create_slicers_direct(file_path: str, 
                         table_name: str = "TB", 
                         target_sheet: str = "T+G",
                         slicer_columns: list = None) -> tuple[bool, int]:
    """
    Crea slicers que filtran TODAS las tablas en la hoja destino.
    
    Args:
        file_path: Ruta del archivo Excel
        table_name: Nombre de la tabla fuente principal
        target_sheet: Hoja donde colocar slicers
        slicer_columns: Lista de columnas específicas para slicers (None = detectar auto)
        
    Returns:
        tuple: (éxito, cantidad_slicers_creados)
    """
    app = None
    wb = None
    
    try:
        logger.info(f"[Slicers] Abriendo: {file_path}")
        
        app = xw.App(visible=False, add_book=False)
        app.display_alerts = False
        app.screen_updating = False
        
        wb = app.books.open(file_path)
        
        # ========================================
        # 1. BUSCAR TABLA PRINCIPAL
        # ========================================
        tbl = None
        table_sheet = None
        
        for sheet in wb.sheets:
            try:
                tbl = sheet.api.ListObjects(table_name)
                table_sheet = sheet
                logger.info(f"[Slicers] Tabla '{table_name}' encontrada en '{sheet.name}'")
                break
            except:
                continue
        
        if not tbl:
            logger.error(f"[Slicers] Tabla '{table_name}' no encontrada")
            wb.close()
            app.quit()
            return False, 0
        
        # ========================================
        # 2. OBTENER HOJA DESTINO Y TODAS SUS TABLAS
        # ========================================
        if target_sheet not in [s.name for s in wb.sheets]:
            target_ws = wb.sheets.add(target_sheet)
            logger.info(f"[Slicers] Creada hoja '{target_sheet}'")
        else:
            target_ws = wb.sheets[target_sheet]
        
        target_api = target_ws.api
        
        # Obtener TODAS las tablas en hoja T+G
        all_tables_in_target = []
        try:
            for tbl_obj in target_api.ListObjects:
                all_tables_in_target.append(tbl_obj)
                logger.info(f"[Slicers] Tabla encontrada en T+G: {tbl_obj.Name}")
        except:
            pass
        
        # ========================================
        # 3. LIMPIAR SLICERS EXISTENTES
        # ========================================
        try:
            for slc in list(target_api.Slicers):
                slc.Delete()
                logger.info(f"[Slicers] Eliminado slicer: {slc.Name}")
        except:
            pass
        
        # ========================================
        # 4. DETERMINAR COLUMNAS PARA SLICERS
        # ========================================
        columns_to_slice = []
        
        if slicer_columns:
            # Usuario especificó columnas
            columns_to_slice = slicer_columns
            logger.info(f"[Slicers] Columnas seleccionadas por usuario: {columns_to_slice}")
        else:
            # Auto-detectar columnas categóricas
            skip_keywords = ['total', 'suma', 'precio', 'monto', 'valor', 'cantidad', 'id', 'ventas', 'stock']
            for col in tbl.ListColumns:
                col_name = col.Name
                if not any(kw in col_name.lower() for kw in skip_keywords):
                    columns_to_slice.append(col_name)
            logger.info(f"[Slicers] Columnas auto-detectadas: {columns_to_slice}")
        
        # ========================================
        # 5. CREAR SLICERS CONECTADOS A TODAS LAS TABLAS
        # ========================================
        TOP_START = 20
        LEFT_START = 600
        SLICER_WIDTH = 200
        SLICER_HEIGHT = 180
        SPACING = 15
        
        top_pos = TOP_START
        created_count = 0
        
        for col_name in columns_to_slice:
            try:
                # Verificar que la columna existe en la tabla principal
                col_exists = False
                for col in tbl.ListColumns:
                    if col.Name == col_name:
                        col_exists = True
                        break
                
                if not col_exists:
                    logger.warning(f"[Slicers] Columna '{col_name}' no existe en tabla {table_name}")
                    continue
                
                # Crear SlicerCache conectado a tabla principal
                cache_name = f"SlicerCache_{col_name}"
                
                try:
                    slicer_cache = wb.api.SlicerCaches.Add2(tbl, col_name, cache_name)
                except:
                    slicer_cache = wb.api.SlicerCaches.Add(tbl, col_name, cache_name)
                
                # ========================================
                # CRÍTICO: CONECTAR SLICER A TODAS LAS TABLAS
                # ========================================
                if all_tables_in_target:
                    for target_table in all_tables_in_target:
                        try:
                            # Verificar que la columna existe en esta tabla también
                            col_exists_in_target = False
                            for col in target_table.ListColumns:
                                if col.Name == col_name:
                                    col_exists_in_target = True
                                    break
                            
                            if col_exists_in_target:
                                # Conectar el slicer a esta tabla adicional
                                slicer_cache.PivotTables.AddPivotTable(target_table)
                                logger.info(f"[Slicers] Conectado a tabla: {target_table.Name}")
                        except Exception as e:
                            logger.warning(f"[Slicers] No se pudo conectar a {target_table.Name}: {e}")
                
                # Crear Slicer visual
                slicer = slicer_cache.Slicers.Add(
                    SlicerDestination=target_api,
                    Name=f"Slicer_{col_name}",
                    Caption=col_name,
                    Top=top_pos,
                    Left=LEFT_START,
                    Width=SLICER_WIDTH,
                    Height=SLICER_HEIGHT
                )
                
                # Estilo
                try:
                    slicer.Style = "SlicerStyleLight2"
                except:
                    pass
                
                logger.info(f"[Slicers] ✓ Creado: {col_name}")
                
                top_pos += SLICER_HEIGHT + SPACING
                created_count += 1
                
            except Exception as e:
                logger.warning(f"[Slicers] Error en columna '{col_name}': {e}")
                continue
        
        # Guardar
        wb.save()
        wb.close()
        app.quit()
        
        logger.info(f"[Slicers] ✓✓✓ Total creados: {created_count}")
        logger.info(f"[Slicers] Conectados a {len(all_tables_in_target)} tablas en '{target_sheet}'")
        
        return True, created_count
        
    except Exception as e:
        logger.error(f"[Slicers] Error crítico: {e}")
        
        if wb:
            try:
                wb.close()
            except:
                pass
        if app:
            try:
                app.quit()
            except:
                pass
        
        return False, 0
